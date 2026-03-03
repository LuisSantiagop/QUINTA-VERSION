import tkinter as tk
from tkinter import messagebox, ttk
from PIL import Image, ImageTk
import pyautogui, time
import win32gui, win32con
import sys
import os
import csv
from datetime import datetime
import pandas as pd
import re
import threading
import sqlite3
from fuzzywuzzy import process
import shutil
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
# Agregar estas importaciones al inicio del archivo
from reportlab.lib.pagesizes import letter, A4
from reportlab.pdfgen import canvas
from reportlab.lib.utils import ImageReader
from reportlab.lib.colors import HexColor
from PIL import ImageGrab
import tempfile
import win32gui
import win32print
# ---------- FUNCIÓN PARA MOVER MOUSE Y HACER DOBLE CLIC ----------
def mover_mouse_y_doble_clic():
    """Mueve el mouse a las coordenadas especificadas y hace doble clic"""
    try:
        # Crear letrero temporal para esta operación
        temp_root = tk.Tk()
        temp_root.withdraw()
        letrero_temp = LetreroTemporal(temp_root)
        letrero_instance = letrero_temp.mostrar_letrero("🖱️ EJECUTANDO MOVIMIENTO DE MOUSE...", 1500)
        
        pyautogui.moveTo(206, 700, duration=0.2)  # RATON
        time.sleep(0.2)
        pyautogui.click()
        time.sleep(0.2)
        pyautogui.click()
        time.sleep(0.2)
        print("✅ Mouse movido y doble clic ejecutado")
        
        # El letrero se cierra automáticamente por el tiempo configurado
        # Pero también lo cerramos explícitamente por si acaso
        temp_root.after(1600, lambda: [letrero_instance.cerrar_letrero(), temp_root.destroy()])
        
        return True
    except Exception as e:
        print(f"❌ Error moviendo mouse: {e}")
        return False


# ========== CONFIGURACIÓN PARA .EXE ==========
#if getattr(sys, 'frozen', False):
    #sys.stdout = open(os.devnull, 'w')
    #sys.stderr = open(os.devnull, 'w')

#pyautogui.FAILSAFE = False
#pyautogui.PAUSE = 0

def encontrar_archivo_datos():
    """
    Busca automáticamente archivos de datos incluidos en el ejecutable
    """
    nombres_posibles = [
        'Etiqueta AUDI interna.xls',
        'Etiqueta AUDI interna.xlsx', 
        'Etiqueta AUDI interna.db',
        'Etiqueta AUDI interna.sqlite'
    ]
    
    # Primero buscar en el directorio del ejecutable
    if getattr(sys, 'frozen', False):
        base_dir = os.path.dirname(sys.executable)
    else:
        base_dir = os.path.dirname(os.path.abspath(__file__))
    
    print(f"🔍 Buscando archivos de datos en: {base_dir}")
    
    for nombre in nombres_posibles:
        ruta = os.path.join(base_dir, nombre)
        if os.path.exists(ruta):
            print(f"✅ Archivo encontrado: {ruta}")
            return ruta
    
    # Buscar en _MEIPASS (archivos extraídos por PyInstaller)
    if hasattr(sys, '_MEIPASS'):
        meipass_dir = sys._MEIPASS
        print(f"🔍 Buscando en _MEIPASS: {meipass_dir}")
        for nombre in nombres_posibles:
            ruta = os.path.join(meipass_dir, nombre)
            if os.path.exists(ruta):
                print(f"✅ Archivo encontrado en MEIPASS: {ruta}")
                return ruta
    
    print("❌ No se encontró ningún archivo de datos")
    print("📋 Archivos buscados:", nombres_posibles)
    return None


def recurso_absoluto(nombre_archivo):
    try:
        if getattr(sys, 'frozen', False):
            directorio_ejecutable = os.path.dirname(sys.executable)
            ruta_ejecutable = os.path.join(directorio_ejecutable, nombre_archivo)
            
            if os.path.exists(ruta_ejecutable):
                return ruta_ejecutable
            
            if hasattr(sys, '_MEIPASS'):
                ruta_meipass = os.path.join(sys._MEIPASS, nombre_archivo)
                if os.path.exists(ruta_meipass):
                    return ruta_meipass
            
            ruta_crear = os.path.join(directorio_ejecutable, nombre_archivo)
            return ruta_crear
        else:
            return nombre_archivo
    except Exception:
        return nombre_archivo

# ---------- CONFIGURACIÓN ----------
CONTRASENA_CORRECTA = "admin123"
ARCHIVO_CODIGOS = "codigos_escaneados.csv"
ARCHIVO_OCULTO = "codigos_backup_hidden.db"
ARCHIVO_SESION = "sesion_guardada.db"  # Archivo separado para sesiones (SQLite)
ARCHIVO_ESCANEOS = "escaneos_continuos.xlsx"  # Nuevo archivo para escaneos continuos
# NUEVA CONFIGURACIÓN: Límite máximo de registros antes de limpiar
MAX_REGISTROS_CSV = 1000  # Máximo de registros en el CSV histórico
MAX_REGISTROS_EXCEL = 500  # Máximo de registros en el Excel de escaneos continuos
#-----------REPORTES----
# ---------- CLASE REPORTE PDF ----------
class ReportePDF:
    def __init__(self):
        self.fecha_actual = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
        
    def generar_reporte_etiqueta(self, numero_parte, codigos_escaneados, meta_total):
        """Genera un reporte PDF con información de la etiqueta impresa"""
        try:
            # Crear nombre de archivo único
            nombre_archivo = f"Reporte_Etiqueta_{numero_parte}_{self.fecha_actual}.pdf"
            archivo_path = recurso_absoluto(nombre_archivo)
            
            # Crear el PDF
            c = canvas.Canvas(archivo_path, pagesize=A4)
            ancho, alto = A4
            
            # Título del reporte
            c.setFont("Helvetica-Bold", 20)
            c.setFillColor(HexColor("#2c3e50"))
            c.drawString(100, alto - 80, "REPORTE DE ETIQUETA IMPRESA")
            
            # Línea decorativa
            c.setStrokeColor(HexColor("#3498db"))
            c.setLineWidth(2)
            c.line(100, alto - 95, 500, alto - 95)
            
            # Información de la etiqueta - en dos columnas
            c.setFont("Helvetica-Bold", 12)
            c.setFillColor(HexColor("#2c3e50"))
            info_y = alto - 130
            
            # Columna izquierda
            c.drawString(100, info_y, "Número de Parte:")
            c.drawString(100, info_y - 25, "Fecha de Impresión:")
            c.drawString(100, info_y - 50, "Meta de Escaneo:")
            c.drawString(100, info_y - 75, "Total Escaneado:")
            c.drawString(100, info_y - 100, "Porcentaje Completado:")
            
            # Valores (columna derecha)
            c.setFont("Helvetica", 12)
            c.setFillColor(HexColor("#34495e"))
            c.drawString(250, info_y, f"{numero_parte}")
            c.drawString(250, info_y - 25, f"{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
            c.drawString(250, info_y - 50, f"{meta_total} códigos")
            c.drawString(250, info_y - 75, f"{len(codigos_escaneados)} códigos")
            
            # Calcular porcentaje
            porcentaje = (len(codigos_escaneados) / meta_total * 100) if meta_total > 0 else 0
            c.drawString(250, info_y - 100, f"{porcentaje:.1f}%")
            
            # Tabla de códigos escaneados (solo los últimos 15)
            y_position = alto - 180
            
            # Título de la tabla
            c.setFont("Helvetica-Bold", 14)
            c.setFillColor(HexColor("#2c3e50"))
            #c.drawString(100, y_position, "ÚLTIMOS CÓDIGOS ESCANEADOS:")
            y_position -= 40
            
            # Encabezados de tabla
            c.setFont("Helvetica-Bold", 11)
            c.setFillColor(HexColor("#ecf0f1"))
            c.rect(100, y_position - 20, 450, 20, fill=True, stroke=True)
            c.setFillColor(HexColor("#2c3e50"))
            c.drawString(110, y_position - 15, "#")
            c.drawString(140, y_position - 15, "CÓDIGO ESCANEADO")
            c.drawString(350, y_position - 15, "FECHA/HORA")
            
            c.setFont("Helvetica", 10)
            c.setFillColor(HexColor("#2c3e50"))
            
            # Tomar solo los últimos 15 códigos (o menos si no hay tantos)
            max_codigos_mostrar = 20
            codigos_a_mostrar = codigos_escaneados[-max_codigos_mostrar:] if len(codigos_escaneados) > max_codigos_mostrar else codigos_escaneados
            
            for i, codigo_info in enumerate(codigos_a_mostrar):
                if y_position - 50 < 100:  # Si se acaba el espacio, nueva página
                    c.showPage()
                    y_position = alto - 100
                
                # Alternar colores de fila
                if i % 2 == 0:
                    c.setFillColor(HexColor("#f8f9fa"))
                else:
                    c.setFillColor(HexColor("#ffffff"))
                
                # Fondo de fila
                c.rect(100, y_position - 45, 450, 25, fill=True, stroke=False)
                
                # Número de fila
                c.setFillColor(HexColor("#2c3e50"))
                c.drawString(115, y_position - 35, f"{len(codigos_escaneados) - len(codigos_a_mostrar) + i + 1:02d}.")
                
                # Código (truncar si es muy largo)
                codigo = str(codigo_info.get('codigo', 'N/A'))
                if len(codigo) > 25:
                    codigo = codigo[:22] + "..."
                c.drawString(140, y_position - 35, codigo)
                
                # Fecha (formatear)
                fecha = codigo_info.get('fecha', 'N/A')
                if fecha != 'N/A':
                    try:
                        # Convertir a formato más legible
                        fecha_dt = datetime.fromisoformat(fecha.replace('Z', '+00:00'))
                        fecha = fecha_dt.strftime('%H:%M:%S')
                    except:
                        pass
                
                c.drawString(350, y_position - 35, fecha)
                
                y_position -= 45
            
            # Nota si hay más códigos no mostrados
            if len(codigos_escaneados) > max_codigos_mostrar:
                c.setFont("Helvetica", 9)
                c.setFillColor(HexColor("#7f8c8d"))
                c.drawString(100, y_position - 20, 
                            f"Nota: Mostrando los últimos {max_codigos_mostrar} de {len(codigos_escaneados)} códigos totales.")
                y_position -= 30
            
            # Intentar capturar NiceLabel
            try:
                captura_path = self.capturar_nicelabel()
                if captura_path:
                    # Nueva página para la captura
                    c.showPage()
                    c.setFont("Helvetica-Bold", 16)
                    c.setFillColor(HexColor("#2c3e50"))
                    c.drawString(100, alto - 80, "ETIQUETA DE NICELABEL")
                    
                    # Línea decorativa
                    c.setStrokeColor(HexColor("#3498db"))
                    c.setLineWidth(2)
                    c.line(100, alto - 95, 500, alto - 95)
                    
                    # Información de la captura
                    c.setFont("Helvetica", 10)
                    c.setFillColor(HexColor("#7f8c8d"))
                    c.drawString(100, alto - 130, f"Captura tomada: {datetime.now().strftime('%H:%M:%S')}")
                    
                    # Insertar imagen (más pequeña para que quepa bien)
                    img = ImageReader(captura_path)
                    
                    # Calcular tamaño manteniendo proporción
                    img_width = 400
                    img_height = 300
                    
                    # Posicionar la imagen
                    img_y = alto - 450
                    c.drawImage(img, 100, img_y, width=img_width, height=img_height, preserveAspectRatio=True)
                    
                    # Nota sobre la captura
                    c.setFont("Helvetica", 9)
                    c.setFillColor(HexColor("#e74c3c"))
                    c.drawString(100, img_y - 20, "Nota: Captura de la Eiqueta")
                    
                    # Limpiar archivo temporal
                    import os
                    os.remove(captura_path)
            except Exception as e:
                print(f"⚠️ No se pudo capturar pantalla: {e}")
                # No mostrar error en el PDF, solo continuar
            
            # Pie de página general
            c.showPage()
            c.setFont("Helvetica", 10)
            c.setFillColor(HexColor("#95a5a6"))
            
            # Línea separadora
            c.setStrokeColor(HexColor("#bdc3c7"))
            c.setLineWidth(1)
            c.line(50, 120, 550, 120)
            
            # Texto del pie
            c.drawString(100, 100, f"Reporte generado automáticamente por Sistema de Escaneo Audi")
            c.drawString(100, 85, f"© {datetime.now().year} Luis Enrique Santiago Pérez. Todos los derechos reservados.")
            
            # Información del sistema
            c.setFont("Helvetica", 8)
            c.drawString(100, 65, f"Archivo: {nombre_archivo} | Fecha: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
            
            # Guardar PDF
            c.save()
            
            print(f"✅ Reporte PDF generado: {archivo_path}")
            print(f"📊 Mostrando {len(codigos_a_mostrar)} de {len(codigos_escaneados)} códigos totales")
            
            return archivo_path
            
        except Exception as e:
            print(f"❌ Error generando reporte PDF: {e}")
            import traceback
            traceback.print_exc()
            return None
    
    def capturar_nicelabel(self):
        """Captura la ventana de NiceLabel O el área de la ventana transparente"""
        try:
            # COORDENADAS DE LA VENTANA TRANSPARENTE (las que me diste)
            # geometry("1180x860+760+234")
            x = 760      # Posición X desde la izquierda
            y = 234      # Posición Y desde arriba
            width = 1180  # Ancho
            height = 860  # Alto
            
            # Calcular coordenadas finales
            x_end = x + width
            y_end = y + height
            
            # Capturar el área específica
            screenshot = ImageGrab.grab(bbox=(x, y, x_end, y_end))
            
            # Guardar temporalmente
            temp_file = tempfile.NamedTemporaryFile(suffix='.png', delete=False)
            screenshot.save(temp_file.name, 'PNG')
            
            print(f"📸 Captura tomada del área: ({x},{y}) a ({x_end},{y_end})")
            return temp_file.name
            
        except Exception as e:
            print(f"❌ Error capturando área específica: {e}")
            
            # Fallback: intentar capturar NiceLabel normalmente
            try:
                def callback(hwnd, windows):
                    if win32gui.IsWindowVisible(hwnd):
                        title = win32gui.GetWindowText(hwnd).lower()
                        if "nicelabel" in title:
                            windows.append(hwnd)
                
                windows = []
                win32gui.EnumWindows(callback, windows)
                
                if windows:
                    hwnd = windows[0]
                    rect = win32gui.GetWindowRect(hwnd)
                    x, y, width, height = rect
                    
                    # Ajustar coordenadas
                    x = max(0, x)
                    y = max(0, y)
                    width = min(width - x, 800)
                    height = min(height - y, 600)
                    
                    screenshot = ImageGrab.grab(bbox=(x, y, x + width, y + height))
                    temp_file = tempfile.NamedTemporaryFile(suffix='.png', delete=False)
                    screenshot.save(temp_file.name, 'PNG')
                    return temp_file.name
                
                return None
                
            except Exception as e2:
                print(f"❌ Error en fallback de captura: {e2}")
                return None
    
    def obtener_codigos_con_fechas(self):
        """Obtiene los códigos escaneados con sus fechas del archivo de escaneos continuos"""
        try:
            archivo_path = recurso_absoluto(ARCHIVO_ESCANEOS)
            
            if not os.path.exists(archivo_path):
                return []
            
            # Leer el archivo Excel
            df = pd.read_excel(archivo_path)
            
            # Obtener los últimos códigos escaneados (última sesión)
            codigos_con_fechas = []
            
            for _, row in df.iterrows():
                codigos_con_fechas.append({
                    'codigo': str(row['Código']),
                    'fecha': str(row['Fecha_Hora']) if 'Fecha_Hora' in df.columns else 'N/A'
                })
            
            return codigos_con_fechas[-20:]  # Últimos 20 códigos máximo
            
        except Exception as e:
            print(f"❌ Error obteniendo códigos con fechas: {e}")
            return []

# ---------- CLASE LETRERO TEMPORAL ----------
class LetreroTemporal:
    def __init__(self, parent):
        self.parent = parent
        self.ventana = None
        self.progress = None
        
    def mostrar_letrero(self, mensaje, duracion=3000):
        """Muestra un letrero grande temporal sobre todas las ventanas"""
        # Cerrar letrero anterior si existe
        if self.ventana and self.ventana.winfo_exists():
            self.ventana.destroy()
            self.ventana = None
            
        # Crear nueva ventana de letrero
        self.ventana = tk.Toplevel(self.parent)
        self.ventana.title("Procesando...")
        
        # Hacer la ventana semi-transparente y siempre visible
        self.ventana.attributes("-topmost", True)
        self.ventana.attributes("-alpha", 0.95)
        self.ventana.overrideredirect(True)
        self.ventana.configure(bg='#2c3e50', bd=2, relief=tk.RAISED)
        
        # Centrar en la pantalla
        ancho = 1900
        alto = 900
        pantalla_ancho = self.ventana.winfo_screenwidth()
        pantalla_alto = self.ventana.winfo_screenheight()
        x = (pantalla_ancho - ancho) // 2
        y = (pantalla_alto - alto) // 2
        self.ventana.geometry(f"{ancho}x{alto}+{x}+{y}")
        
        # Frame principal
        frame_principal = tk.Frame(self.ventana, bg='#2c3e50', padx=20, pady=20)
        frame_principal.pack(fill="both", expand=True)
        
        # Icono de carga
        icono_label = tk.Label(
            frame_principal, 
            text="⏳", 
            font=("Arial", 24),
            bg='#2c3e50', 
            fg='#ecf0f1'
        )
        icono_label.pack(pady=(0, 10))
        
        # Mensaje principal
        mensaje_label = tk.Label(
            frame_principal, 
            text=mensaje,
            font=("Segoe UI", 16, "bold"),
            bg='#2c3e50', 
            fg='#ecf0f1',
            wraplength=600,
            justify="center"
        )
        mensaje_label.pack(pady=5)
        
        # Barra de progreso
        self.progress = ttk.Progressbar(
            frame_principal, 
            mode='indeterminate',
            length=400
        )
        self.progress.pack(pady=15)
        self.progress.start()
        
        # Mostrar ventana
        self.ventana.deiconify()
        self.ventana.lift()
        self.ventana.update()
        
        # Programar cierre automático
        if duracion > 0:
            self.ventana.after(duracion, self.cerrar_letrero)
            
        return self  # ← CAMBIO IMPORTANTE: Retornar la instancia, no la ventana
    
    def cerrar_letrero(self):
        """Cierra el letrero temporal"""
        if self.ventana and self.ventana.winfo_exists():
            if self.progress:
                self.progress.stop()
            self.ventana.destroy()
            self.ventana = None
            self.progress = None




# ---------- CLASE BLOQUEADOR PANTALLA ----------
class BloqueadorPantalla:
    def __init__(self, root):
        self.root = root
        self.ventana_bloqueo = None
        self.activo = False
        
    def mostrar_bloqueador(self):
        if self.activo:
            self.ocultar_bloqueador()
            return
            
        self.ventana_bloqueo = tk.Toplevel(self.root)
        self.ventana_bloqueo.title("Bloqueador de Pantalla")
        self.ventana_bloqueo.attributes("-fullscreen", True)
        self.ventana_bloqueo.configure(bg="black")
        self.ventana_bloqueo.attributes("-topmost", True)
        self.ventana_bloqueo.overrideredirect(True)
        
        frame_central = tk.Frame(self.ventana_bloqueo, bg="black")
        frame_central.place(relx=0.5, rely=0.5, anchor="center")
        
        mensaje = tk.Label(frame_central, 
                          text="🔒 PANTALLA BLOQUEADA\n\nIngresa la contraseña para desbloquear",
                          font=("Segoe UI", 24, "bold"),
                          fg="white", 
                          bg="black",
                          justify="center")
        mensaje.pack(pady=20)
        
        self.entry_pass_bloqueo = ttk.Entry(frame_central, 
                                           show="*", 
                                           font=("Segoe UI", 16),
                                           width=20)
        self.entry_pass_bloqueo.pack(pady=10)
        self.entry_pass_bloqueo.focus()
        self.entry_pass_bloqueo.bind("<Return>", self.validar_desbloqueo)
        
        btn_desbloquear = ttk.Button(frame_central, 
                                    text="Desbloquear", 
                                    command=self.validar_desbloqueo)
        btn_desbloquear.pack(pady=10)
        
        self.activo = True
        
    def validar_desbloqueo(self, event=None):
        if self.entry_pass_bloqueo.get() == CONTRASENA_CORRECTA:
            self.ocultar_bloqueador()
        else:
            messagebox.showerror("Error", "Contraseña incorrecta")
            self.entry_pass_bloqueo.delete(0, tk.END)
            self.entry_pass_bloqueo.focus()
            
    def ocultar_bloqueador(self):
        if self.ventana_bloqueo and self.ventana_bloqueo.winfo_exists():
            self.ventana_bloqueo.destroy()
        self.activo = False

# ---------- CLASE CONTROL VISIBILIDAD ----------
class ControlVisibilidad:
    def __init__(self, root):
        self.root = root
        self.ventana_control = None
        
    def mostrar_control_visibilidad(self):
        self.solicitar_contrasena(self.crear_ventana_control)
    
    def solicitar_contrasena(self, callback):
        ventana_pass = tk.Toplevel(self.root)
        ventana_pass.title("Contraseña Requerida")
        ventana_pass.geometry("300x150+600+400")
        ventana_pass.attributes("-topmost", True)
        ventana_pass.resizable(False, False)
        ventana_pass.grab_set()
        
        ttk.Label(ventana_pass, text="Contraseña de administrador:").pack(pady=15)
        
        entry_pass = ttk.Entry(ventana_pass, show="*")
        entry_pass.pack(pady=5, padx=20, fill="x")
        entry_pass.focus()
        
        def verificar():
            if entry_pass.get() == CONTRASENA_CORRECTA:
                ventana_pass.destroy()
                callback()
            else:
                messagebox.showerror("Error", "Contraseña incorrecta")
                entry_pass.delete(0, tk.END)
                entry_pass.focus()
                
        entry_pass.bind("<Return>", lambda e: verificar())
        ttk.Button(ventana_pass, text="Aceptar", command=verificar).pack(pady=10)
    
    def crear_ventana_control(self):
        if self.ventana_control and self.ventana_control.winfo_exists():
            self.ventana_control.destroy()
            
        self.ventana_control = tk.Toplevel(self.root)
        self.ventana_control.title("🎛 Control de Visibilidad")
        self.ventana_control.geometry("300x300+1100+100")
        self.ventana_control.attributes("-topmost", True)
        self.ventana_control.resizable(False, False)
        self.ventana_control.configure(bg="#2b2b2b")
        self.ventana_control.protocol("WM_DELETE_WINDOW", self.ocultar_control)
        
        main_frame = tk.Frame(self.ventana_control, bg="#2b2b2b", padx=15, pady=15)
        main_frame.pack(fill="both", expand=True)
        
        titulo = tk.Label(main_frame, text="👁 Control de Visibilidad", 
                         font=("Segoe UI", 12, "bold"), 
                         fg="white", bg="#2b2b2b")
        titulo.pack(pady=(0, 15))
        
        check_frame = tk.Frame(main_frame, bg="#2b2b2b")
        check_frame.pack(fill="x", pady=5)
        
        self.var_principal = tk.BooleanVar(value=True)
        self.var_mouse = tk.BooleanVar(value=True)
        self.var_blanca = tk.BooleanVar(value=True)
        self.var_blanca2 = tk.BooleanVar(value=True)
        self.var_transparente = tk.BooleanVar(value=True)
        
        cb_principal = tk.Checkbutton(check_frame, text="Ventana Principal", 
                                   variable=self.var_principal,
                                   command=self.toggle_ventana_principal,
                                   fg="white", bg="#2b2b2b", 
                                   selectcolor="#444444",
                                   activebackground="#2b2b2b",
                                   activeforeground="white",
                                   font=("Segoe UI", 10))
        cb_principal.pack(anchor="w", pady=5)
        
        cb_mouse = tk.Checkbutton(check_frame, text="Ventana MOUSE", 
                                 variable=self.var_mouse,
                                 command=self.toggle_ventana_mouse,
                                 fg="white", bg="#2b2b2b",
                                 selectcolor="#444444",
                                 activebackground="#2b2b2b",
                                 activeforeground="white",
                                 font=("Segoe UI", 10))
        cb_mouse.pack(anchor="w", pady=5)
        
        cb_blanca = tk.Checkbutton(check_frame, text="Ventana Blanca (Contador)", 
                                 variable=self.var_blanca,
                                 command=self.toggle_ventana_blanca,
                                 fg="white", bg="#2b2b2b",
                                 selectcolor="#444444",
                                 activebackground="#2b2b2b",
                                 activeforeground="white",
                                 font=("Segoe UI", 10))
        cb_blanca.pack(anchor="w", pady=5)
        
        cb_blanca2 = tk.Checkbutton(check_frame, text="Ventana Blanca 2 (Info)", 
                                  variable=self.var_blanca2,
                                  command=self.toggle_ventana_blanca2,
                                  fg="white", bg="#2b2b2b",
                                  selectcolor="#444444",
                                  activebackground="#2b2b2b",
                                  activeforeground="white",
                                  font=("Segoe UI", 10))
        cb_blanca2.pack(anchor="w", pady=5)
        
        cb_transparente = tk.Checkbutton(check_frame, text="", 
                                       variable=self.var_transparente,
                                       command=self.toggle_ventana_transparente,
                                       fg="white", bg="#2b2b2b",
                                       selectcolor="#444444",
                                       activebackground="#2b2b2b",
                                       activeforeground="white",
                                       font=("Segoe UI", 10))
        cb_transparente.pack(anchor="w", pady=5)
        
        btn_bloqueador = tk.Button(check_frame, text="🖥 Bloquear Pantalla", 
                                  command=self.mostrar_bloqueador_pantalla,
                                  font=("Segoe UI", 10),
                                  bg="#d9534f", fg="white",
                                  relief="flat", padx=10, pady=5)
        btn_bloqueador.pack(anchor="w", pady=10)
        
        btn_frame = tk.Frame(main_frame, bg="#2b2b2b")
        btn_frame.pack(fill="x", pady=(10, 5))
        
        btn_cerrar = tk.Button(btn_frame, text="Cerrar", 
                               command=self.ocultar_control,
                               font=("Segoe UI", 10),
                               bg="#555555", fg="white",
                               relief="flat", padx=20, pady=5)
        btn_cerrar.pack()
        
        self.actualizar_posicion()
    
    def toggle_ventana_blanca(self):
        if hasattr(self, 'ventana_blanca') and self.ventana_blanca:
            if self.var_blanca.get():
                self.ventana_blanca.mostrar()
            else:
                self.ventana_blanca.ocultar()
    
    def toggle_ventana_blanca2(self):
        if hasattr(self, 'ventana_blanca2') and self.ventana_blanca2:
            if self.var_blanca2.get():
                self.ventana_blanca2.mostrar()
            else:
                self.ventana_blanca2.ocultar()
    
    def toggle_ventana_transparente(self):
        if hasattr(self, 'ventana_transparente') and self.ventana_transparente:
            if self.var_transparente.get():
                self.ventana_transparente.mostrar()
            else:
                self.ventana_transparente.ocultar()
    
    def toggle_ventana_principal(self):
        if hasattr(self, 'app_bloqueo'):
            if self.var_principal.get():
                self.app_bloqueo.root.deiconify()
            else:
                self.app_bloqueo.root.withdraw()
    
    def toggle_ventana_mouse(self):
        if hasattr(self, 'mouse_app'):
            if self.var_mouse.get():
                self.mouse_app.root_mouse.deiconify()
            else:
                self.mouse_app.root_mouse.withdraw()
    
    def mostrar_bloqueador_pantalla(self):
        if hasattr(self, 'bloqueador_pantalla'):
            self.bloqueador_pantalla.mostrar_bloqueador()
    
    def actualizar_posicion(self):
        if self.ventana_control and self.ventana_control.winfo_exists():
            x = self.root.winfo_x() + self.root.winfo_width() - 320
            y = self.root.winfo_y() + 50
            self.ventana_control.geometry(f"+{x}+{y}")
    
    def ocultar_control(self):
        if self.ventana_control and self.ventana_control.winfo_exists():
            self.ventana_control.destroy()
    
    def set_apps(self, app_bloqueo, mouse_app, bloqueador_pantalla, ventana_blanca=None, ventana_blanca2=None, ventana_transparente=None, ventana_pequena=None):
        self.app_bloqueo = app_bloqueo
        self.mouse_app = mouse_app
        self.bloqueador_pantalla = bloqueador_pantalla
        self.ventana_blanca = ventana_blanca
        self.ventana_blanca2 = ventana_blanca2
        self.ventana_transparente = ventana_transparente
        self.ventana_pequena = ventana_pequena  # NUEVO: agregar ventana pequeña

# ---------- CLASE BUSCADOR CODIGOS ----------
class BuscadorCodigos:
    def __init__(self, root, app_bloqueo):
        self.root = root
        self.app_bloqueo = app_bloqueo
        
    def mostrar_buscador(self):
        self.solicitar_contrasena(self.crear_ventana_buscador)
    
    def solicitar_contrasena(self, callback):
        ventana_pass = tk.Toplevel(self.root)
        ventana_pass.title("Contraseña Requerida")
        ventana_pass.geometry("300x150+600+400")
        ventana_pass.attributes("-topmost", True)
        ventana_pass.resizable(False, False)
        ventana_pass.grab_set()
        
        ttk.Label(ventana_pass, text="Contraseña de administrador:").pack(pady=15)
        
        entry_pass = ttk.Entry(ventana_pass, show="*")
        entry_pass.pack(pady=5, padx=20, fill="x")
        entry_pass.focus()
        
        def verificar():
            if entry_pass.get() == CONTRASENA_CORRECTA:
                ventana_pass.destroy()
                callback()
            else:
                messagebox.showerror("Error", "Contraseña incorrecta")
                entry_pass.delete(0, tk.END)
                entry_pass.focus()
                
        entry_pass.bind("<Return>", lambda e: verificar())
        ttk.Button(ventana_pass, text="Aceptar", command=verificar).pack(pady=10)
    
    def crear_ventana_buscador(self):
        self.ventana_buscador = tk.Toplevel(self.root)
        self.ventana_buscador.title("🔍 Buscar y Eliminar Códigos")
        self.ventana_buscador.geometry("700x500+500+200")
        self.ventana_buscador.attributes("-topmost", True)
        self.ventana_buscador.resizable(False, False)
        
        main_frame = ttk.Frame(self.ventana_buscador)
        main_frame.pack(fill="both", expand=True, padx=10, pady=10)
        
        notebook = ttk.Notebook(main_frame)
        notebook.pack(fill="both", expand=True)
        
        frame_historial = ttk.Frame(notebook)
        notebook.add(frame_historial, text="📋 Historial Completo")
        
        frame_sesion = ttk.Frame(notebook)
        notebook.add(frame_sesion, text="🔄 Sesión Actual")
        
        self.configurar_pestana_historial(frame_historial)
        self.configurar_pestana_sesion(frame_sesion)
        
    
    def configurar_pestana_historial(self, parent):
        search_frame = ttk.Frame(parent)
        search_frame.pack(fill="x", pady=(0, 10))
        
        ttk.Label(search_frame, text="Buscar en historial:").pack(side="left")
        
        
        self.entry_busqueda_historial = ttk.Entry(search_frame, font=("Segoe UI", 11))
        self.entry_busqueda_historial.pack(side="left", fill="x", expand=True, padx=(10, 5))
        self.entry_busqueda_historial.bind("<KeyRelease>", self.buscar_codigos_historial)
        
        btn_limpiar_historial = ttk.Button(search_frame, text="Limpiar", command=self.limpiar_busqueda_historial)
        btn_limpiar_historial.pack(side="left", padx=(5, 0))
        
        self.lista_historial = tk.Listbox(parent, font=("Segoe UI", 11), height=15)
        self.lista_historial.pack(fill="both", expand=True, pady=(0, 10))
        
        scrollbar_historial = ttk.Scrollbar(self.lista_historial)
        scrollbar_historial.pack(side="right", fill="y")
        self.lista_historial.config(yscrollcommand=scrollbar_historial.set)
        scrollbar_historial.config(command=self.lista_historial.yview)
        
        btn_frame_historial = ttk.Frame(parent)
        btn_frame_historial.pack(fill="x")
        
        btn_eliminar_historial = ttk.Button(btn_frame_historial, text="🗑 Eliminar del Historial", 
                                          command=self.eliminar_codigo_historial,
                                          style="Danger.TButton")
        btn_eliminar_historial.pack(side="left", padx=(0, 10))
        
        self.cargar_historial_completo()
    
    def configurar_pestana_sesion(self, parent):
        search_frame_sesion = ttk.Frame(parent)
        search_frame_sesion.pack(fill="x", pady=(0, 10))
        
        ttk.Label(search_frame_sesion, text="Buscar en sesión actual:").pack(side="left")
        
        self.entry_busqueda_sesion = ttk.Entry(search_frame_sesion, font=("Segoe UI", 11))
        self.entry_busqueda_sesion.pack(side="left", fill="x", expand=True, padx=(10, 5))
        self.entry_busqueda_sesion.bind("<KeyRelease>", self.buscar_codigos_sesion)
        
        btn_limpiar_sesion = ttk.Button(search_frame_sesion, text="Limpiar", command=self.limpiar_busqueda_sesion)
        btn_limpiar_sesion.pack(side="left", padx=(5, 0))
        
        self.lista_sesion = tk.Listbox(parent, font=("Segoe UI", 11), height=15)
        self.lista_sesion.pack(fill="both", expand=True, pady=(0, 10))
        
        scrollbar_sesion = ttk.Scrollbar(self.lista_sesion)
        scrollbar_sesion.pack(side="right", fill="y")
        self.lista_sesion.config(yscrollcommand=scrollbar_sesion.set)
        scrollbar_sesion.config(command=self.lista_sesion.yview)
        
        btn_frame_sesion = ttk.Frame(parent)
        btn_frame_sesion.pack(fill="x")
        
        btn_eliminar_sesion = ttk.Button(btn_frame_sesion, text="🗑 Eliminar de Sesión", 
                                       command=self.eliminar_codigo_sesion,
                                       style="Danger.TButton")
        btn_eliminar_sesion.pack(side="left", padx=(0, 10))
        
        btn_cerrar = ttk.Button(btn_frame_sesion, text="Cerrar", command=self.ventana_buscador.destroy)
        btn_cerrar.pack(side="right")
        
        self.cargar_sesion_actual()
    
    def cargar_historial_completo(self):
        try:
            archivo_path = recurso_absoluto(ARCHIVO_CODIGOS)
            if os.path.exists(archivo_path):
                with open(archivo_path, "r", encoding="utf-8") as f:
                    lector = csv.reader(f)
                    self.historial_completo = []
                    for fila in lector:
                        if fila and fila[0].strip():
                            self.historial_completo.append({
                                'codigo': fila[0],
                                'fecha': fila[1] if len(fila) > 1 else 'Fecha desconocida'
                            })
                self.actualizar_lista_historial(self.historial_completo)
        except Exception as e:
            messagebox.showerror("Error", f"No se pudieron cargar los códigos: {str(e)}")
    
    def cargar_sesion_actual(self):
        try:
            self.sesion_actual = []
            if hasattr(self.app_bloqueo, 'codigos') and self.app_bloqueo.codigos:
                for i, codigo in enumerate(self.app_bloqueo.codigos, 1):
                    self.sesion_actual.append({
                        'codigo': codigo,
                        'numero': i
                    })
            self.actualizar_lista_sesion(self.sesion_actual)
        except Exception as e:
            messagebox.showerror("Error", f"No se pudieron cargar los códigos de la sesión: {str(e)}")
    
    def buscar_codigos_historial(self, event=None):
        texto_busqueda = self.entry_busqueda_historial.get().strip().upper()
        
        if not texto_busqueda:
            self.actualizar_lista_historial(self.historial_completo)
            return
            
        resultados = []
        for item in self.historial_completo:
            if texto_busqueda in item['codigo'].upper():
                resultados.append(item)
                
        self.actualizar_lista_historial(resultados)
    
    def buscar_codigos_sesion(self, event=None):
        texto_busqueda = self.entry_busqueda_sesion.get().strip().upper()
        
        if not texto_busqueda:
            self.actualizar_lista_sesion(self.sesion_actual)
            return
            
        resultados = []
        for item in self.sesion_actual:
            if texto_busqueda in item['codigo'].upper():
                resultados.append(item)
                
        self.actualizar_lista_sesion(resultados)
    
    def actualizar_lista_historial(self, items):
        self.lista_historial.delete(0, tk.END)
        for item in items:
            self.lista_historial.insert(tk.END, f"{item['codigo']} - {item['fecha']}")
    
    def actualizar_lista_sesion(self, items):
        self.lista_sesion.delete(0, tk.END)
        for item in items:
            self.lista_sesion.insert(tk.END, f"{item['numero']}. {item['codigo']}")
    
    def limpiar_busqueda_historial(self):
        self.entry_busqueda_historial.delete(0, tk.END)
        self.cargar_historial_completo()
    
    def limpiar_busqueda_sesion(self):
        self.entry_busqueda_sesion.delete(0, tk.END)
        self.cargar_sesion_actual()
    
    def eliminar_codigo_historial(self):
        seleccion = self.lista_historial.curselection()
        if not seleccion:
            messagebox.showwarning("Advertencia", "Selecciona un código para eliminar")
            return
            
        codigo_completo = self.lista_historial.get(seleccion[0])
        codigo = codigo_completo.split(' - ')[0]
        
        if messagebox.askyesno("Confirmar", f"¿Estás seguro de eliminar el código del historial:\n{codigo}?"):
            if self.eliminar_codigo_archivo(codigo):
                self.cargar_historial_completo()
                self.cargar_sesion_actual()
    
    def eliminar_codigo_sesion(self):
        seleccion = self.lista_sesion.curselection()
        if not seleccion:
            messagebox.showwarning("Advertencia", "Selecciona un código para eliminar")
            return
            
        codigo_completo = self.lista_sesion.get(seleccion[0])
        partes = codigo_completo.split('. ', 1)
        if len(partes) == 2:
            numero = int(partes[0])
            codigo = partes[1]
            
            if messagebox.askyesno("Confirmar", 
                                 f"¿Estás seguro de eliminar este código?\n\n"
                                 f"📋 Código: {codigo}\n\n"
                                 f"⚠️ Esto eliminará el código:\n"
                                 f"• De la sesión actual\n"
                                 f"• Del historial permanente\n"
                                 f"• El contador aumentará en 1"):
                if self.eliminar_codigo_sesion_actual(numero, codigo):
                    # ACTUALIZAR LA LISTA DE LA SESIÓN INMEDIATAMENTE
                    self.cargar_sesion_actual()
                    
                    # ACTUALIZAR CACHE DE CÓDIGOS GUARDADOS
                    if hasattr(self.app_bloqueo, 'codigos_guardados'):
                        self.app_bloqueo.codigos_guardados = cargar_codigos_guardados()
                    
                    messagebox.showinfo("Éxito", 
                                      f"✅ Código eliminado completamente:\n\n"
                                      f"• Sesión actual: ❌ Removido\n"
                                      f"• Historial CSV: ❌ Eliminado\n"
                                      f"• Códigos faltantes: ↗️ Aumentó en 1")
                else:
                    messagebox.showerror("Error", "No se pudo eliminar el código")
        else:
            messagebox.showerror("Error", "Formato de código inválido")

    def normalizar_codigo_para_comparacion(self, codigo):
        """Normaliza código para comparación (igual que en AppBloqueo)"""
        if not codigo:
            return ""
        codigo_normalizado = str(codigo).upper().replace(" ", "")
        codigo_normalizado = re.sub(r'[^A-Z0-9]', '', codigo_normalizado)
        return codigo_normalizado

    def eliminar_codigo_escaneos_continuos(self, codigo):
        """Elimina un código del archivo de escaneos continuos"""
        try:
            archivo_path = recurso_absoluto(ARCHIVO_ESCANEOS)
            
            if not os.path.exists(archivo_path):
                return True
                
            # Normalizar código para búsqueda
            codigo_eliminar_normalizado = self.normalizar_codigo_para_comparacion(codigo)
            
            # Leer el archivo Excel
            df = pd.read_excel(archivo_path)
            
            # Filtrar las filas que NO coincidan con el código a eliminar
            filas_originales = len(df)
            
            # Crear columna temporal normalizada para comparación
            df['Codigo_Normalizado'] = df['Código'].apply(
                lambda x: self.normalizar_codigo_para_comparacion(str(x))
            )
            
            # Filtrar
            df_filtrado = df[df['Codigo_Normalizado'] != codigo_eliminar_normalizado]
            filas_filtradas = len(df_filtrado)
            
            # Eliminar columna temporal
            df_filtrado = df_filtrado.drop('Codigo_Normalizado', axis=1)
            
            # Guardar solo si hubo cambios
            if filas_filtradas < filas_originales:
                df_filtrado.to_excel(archivo_path, index=False)
                eliminados = filas_originales - filas_filtradas
                print(f"✅ Eliminados {eliminados} registros de escaneos continuos")
                return True
            else:
                print(f"⚠️ Código no encontrado en escaneos continuos: {codigo}")
                return True
                
        except Exception as e:
            print(f"❌ Error eliminando de escaneos continuos: {e}")
            return False

    def eliminar_codigo_sesion_actual(self, numero, codigo):
        try:
            if hasattr(self.app_bloqueo, 'codigos'):
                # Buscar el código exacto en la lista
                codigo_encontrado = None
                for c in self.app_bloqueo.codigos:
                    if self.normalizar_codigo_para_comparacion(c) == self.normalizar_codigo_para_comparacion(codigo):
                        codigo_encontrado = c
                        break
                
                if codigo_encontrado and codigo_encontrado in self.app_bloqueo.codigos:
                    # Eliminar de la sesión actual
                    self.app_bloqueo.codigos.remove(codigo_encontrado)
                    
                    # ELIMINAR DE TODOS LOS ARCHIVOS
                    self.eliminar_codigo_archivo(codigo_encontrado)  # CSV histórico
                    self.eliminar_codigo_escaneos_continuos(codigo_encontrado)  # Excel continuos
                    
                    # Actualizar la lista en la interfaz
                    self.app_bloqueo.lista.delete(0, tk.END)
                    for i, cod in enumerate(self.app_bloqueo.codigos, 1):
                        self.app_bloqueo.lista.insert(tk.END, f"{i}. {cod}")
                    
                    # Reactivar entrada si es necesario
                    if len(self.app_bloqueo.codigos) < self.app_bloqueo.meta:
                        self.app_bloqueo.entry.config(state=tk.NORMAL)
                    
                    # Actualizar ventana blanca (FALTANTES)
                    if hasattr(self.app_bloqueo, 'control_visibilidad') and hasattr(self.app_bloqueo.control_visibilidad, 'ventana_blanca'):
                        self.app_bloqueo.control_visibilidad.ventana_blanca.actualizar_contador(
                            self.app_bloqueo.meta, 
                            len(self.app_bloqueo.codigos)
                        )
                    
                    # Guardar cambios en la sesión
                    if hasattr(self.app_bloqueo, 'guardar_sesion_actual'):
                        self.app_bloqueo.guardar_sesion_actual()
                    
                    print(f"✅ Código eliminado completamente: '{codigo_encontrado}'")
                    return True
                else:
                    print(f"❌ Código no encontrado en sesión: '{codigo}'")
                    return False
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo eliminar el código de la sesión: {str(e)}")
            return False

    def eliminar_codigo_archivo(self, codigo_eliminar):
        try:
            archivo_path = recurso_absoluto(ARCHIVO_CODIGOS)
            
            if not os.path.exists(archivo_path):
                return True
                
            # Normalizar el código a eliminar
            codigo_eliminar_normalizado = self.normalizar_codigo_para_comparacion(codigo_eliminar)
            
            codigos_guardar = []
            eliminados = 0
            
            with open(archivo_path, "r", encoding="utf-8") as f:
                lector = csv.reader(f)
                for fila in lector:
                    if fila and fila[0].strip():
                        # Normalizar cada código del archivo para comparar
                        codigo_archivo_normalizado = self.normalizar_codigo_para_comparacion(fila[0])
                        if codigo_archivo_normalizado != codigo_eliminar_normalizado:
                            codigos_guardar.append(fila)
                        else:
                            eliminados += 1
            
            # Solo reescribir si se encontraron coincidencias
            if eliminados > 0:
                with open(archivo_path, "w", newline="", encoding="utf-8") as f:
                    escritor = csv.writer(f)
                    for fila in codigos_guardar:
                        escritor.writerow(fila)
                
                print(f"✅ Eliminados {eliminados} registros del historial para: {codigo_eliminar}")
                return True
            else:
                print(f"⚠️ No se encontró el código en el historial: {codigo_eliminar}")
                return True  # Consideramos éxito aunque no se encontrara
                
        except Exception as e:
            print(f"❌ Error eliminando código del archivo: {e}")
            messagebox.showerror("Error", f"No se pudo eliminar el código del historial: {str(e)}")
            return False

# ---------- FUNCIONES DE ARCHIVO ----------
def limpiar_archivo_si_es_necesario(archivo_path, max_registros):
    """Limpia el archivo si excede el máximo de registros, manteniendo los más recientes"""
    try:
        if not os.path.exists(archivo_path):
            return True
            
        # Contar líneas actuales
        with open(archivo_path, "r", encoding="utf-8") as f:
            lineas = f.readlines()
        
        total_lineas = len(lineas)
        
        # Si no excede el límite, no hacer nada
        if total_lineas <= max_registros:
            return True
            
        # Calcular cuántas líneas eliminar (mantener las más recientes)
        lineas_a_eliminar = total_lineas - max_registros
        
        print(f"🧹 Limpiando archivo {os.path.basename(archivo_path)}: {total_lineas} -> {max_registros} registros")
        
        # Mantener solo las líneas más recientes
        lineas_guardar = lineas[lineas_a_eliminar:]
        
        # Reescribir archivo
        with open(archivo_path, "w", encoding="utf-8") as f:
            f.writelines(lineas_guardar)
            
        print(f"✅ Archivo limpiado: eliminados {lineas_a_eliminar} registros antiguos")
        return True
        
    except Exception as e:
        print(f"❌ Error limpiando archivo {archivo_path}: {e}")
        return False

def limpiar_excel_si_es_necesario(archivo_path, max_registros):
    """Limpia el archivo Excel si excede el máximo de registros, manteniendo los más recientes"""
    try:
        if not os.path.exists(archivo_path):
            return True
            
        # Leer el archivo Excel
        df = pd.read_excel(archivo_path)
        
        total_registros = len(df)
        
        # Si no excede el límite, no hacer nada
        if total_registros <= max_registros:
            return True
            
        # Calcular cuántos registros eliminar (mantener los más recientes)
        registros_a_eliminar = total_registros - max_registros
        
        print(f"🧹 Limpiando Excel {os.path.basename(archivo_path)}: {total_registros} -> {max_registros} registros")
        
        # Mantener solo los registros más recientes (eliminar los más antiguos)
        df_limpiado = df.iloc[registros_a_eliminar:].reset_index(drop=True)
        
        # Guardar archivo limpiado
        with pd.ExcelWriter(archivo_path, engine='openpyxl') as writer:
            df_limpiado.to_excel(writer, index=False, sheet_name='Escaneos_Continuos')
            
            # Formato
            workbook = writer.book
            worksheet = writer.sheets['Escaneos_Continuos']
            
            # Encabezados en negrita
            for cell in ['A1', 'B1', 'C1']:
                worksheet[cell].font = Font(bold=True)
                worksheet[cell].fill = PatternFill(start_color="DDDDDD", end_color="DDDDDD", fill_type="solid")
            
            # Ajustar anchos de columna
            worksheet.column_dimensions['A'].width = 30
            worksheet.column_dimensions['B'].width = 25
            worksheet.column_dimensions['C'].width = 25
        
        print(f"✅ Excel limpiado: eliminados {registros_a_eliminar} registros antiguos")
        return True
        
    except Exception as e:
        print(f"❌ Error limpiando Excel {archivo_path}: {e}")
        return False

def cargar_codigos_guardados():
    codigos = set()
    try:
        archivo_path = recurso_absoluto(ARCHIVO_CODIGOS)
        
        if os.path.exists(archivo_path):
            with open(archivo_path, "r", encoding="utf-8") as f:
                lector = csv.reader(f)
                for fila in lector:
                    if fila and fila[0].strip():
                        # Normalizar al cargar para comparación consistente
                        codigo_normalizado = re.sub(r'[^A-Z0-9]', '', fila[0].upper().replace(" ", ""))
                        codigos.add(codigo_normalizado)
        else:
            with open(archivo_path, "w", encoding="utf-8") as f:
                pass
            
    except Exception:
        pass
    return codigos

def guardar_codigo(codigo):
    """Guarda un código individual en el historial CSV y limpia si es necesario"""
    try:
        if not codigo or not codigo.strip():
            return
            
        archivo_path = recurso_absoluto(ARCHIVO_CODIGOS)
        
        directorio = os.path.dirname(archivo_path)
        if directorio and not os.path.exists(directorio):
            os.makedirs(directorio, exist_ok=True)
        
        # Verificar y limpiar archivo antes de agregar nuevo registro
        limpiar_archivo_si_es_necesario(archivo_path, MAX_REGISTROS_CSV)
        
        with open(archivo_path, "a", newline="", encoding="utf-8") as f:
            escritor = csv.writer(f)
            escritor.writerow([codigo, datetime.now().isoformat()])
            
    except Exception as e:
        print(f"❌ Error guardando código: {e}")

def guardar_codigos_completos(codigos):
    """Guarda todos los códigos de una sesión completada en el historial CSV"""
    try:
        if not codigos:
            return
            
        archivo_path = recurso_absoluto(ARCHIVO_CODIGOS)
        
        directorio = os.path.dirname(archivo_path)
        if directorio and not os.path.exists(directorio):
            os.makedirs(directorio, exist_ok=True)
        
        # Verificar y limpiar archivo antes de agregar nuevos registros
        limpiar_archivo_si_es_necesario(archivo_path, MAX_REGISTROS_CSV)
        
        with open(archivo_path, "a", newline="", encoding="utf-8") as f:
            escritor = csv.writer(f)
            for codigo in codigos:
                if codigo and codigo.strip():
                    escritor.writerow([codigo, datetime.now().isoformat()])
                    
        print(f"✅ {len(codigos)} códigos guardados en el historial CSV")
            
    except Exception as e:
        print(f"❌ Error guardando códigos en historial: {e}")

def eliminar_codigos_del_csv(codigos_a_eliminar):
    try:
        if not codigos_a_eliminar:
            return True
            
        archivo_path = recurso_absoluto(ARCHIVO_CODIGOS)
        
        if not os.path.exists(archivo_path):
            return True
            
        codigos_guardar = []
        with open(archivo_path, "r", encoding="utf-8") as f:
            lector = csv.reader(f)
            for fila in lector:
                if fila and fila[0].strip():
                    # Normalizar para comparación
                    codigo_archivo_normalizado = re.sub(r'[^A-Z0-9]', '', fila[0].upper().replace(" ", ""))
                    codigos_a_eliminar_normalizados = [re.sub(r'[^A-Z0-9]', '', str(c).upper().replace(" ", "")) for c in codigos_a_eliminar]
                    
                    if codigo_archivo_normalizado not in codigos_a_eliminar_normalizados:
                        codigos_guardar.append(fila)
        
        with open(archivo_path, "w", newline="", encoding="utf-8") as f:
            escritor = csv.writer(f)
            for fila in codigos_guardar:
                escritor.writerow(fila)
        
        return True
        
    except Exception as e:
        print(f"Error eliminando códigos del CSV: {e}")
        return False

def exportar_excel_y_copia():
    try:
        archivo_path = recurso_absoluto(ARCHIVO_CODIGOS)
        
        if not os.path.exists(archivo_path):
            return False
            
        datos = []
        with open(archivo_path, "r", encoding="utf-8") as f:
            lector = csv.reader(f)
            for fila in lector:
                if fila and fila[0].strip():
                    datos.append(fila)
        
        if not datos:
            return False
            
        fecha_actual = datetime.now().strftime("%Y%m%d_%H%M%S")
        nombre_excel = f"codigos_escaneados_{fecha_actual}.xlsx"
        excel_path = recurso_absoluto(nombre_excel)
        
        wb = Workbook()
        ws = wb.active
        ws.title = "Códigos Escaneados"
        
        ws['A1'] = "Código"
        ws['B1'] = "Fecha y Hora"
        
        for cell in ['A1', 'B1']:
            ws[cell].font = Font(bold=True)
            ws[cell].fill = PatternFill(start_color="DDDDDD", end_color="DDDDDD", fill_type="solid")
        
        for i, fila in enumerate(datos, start=2):
            ws[f'A{i}'] = fila[0]
            if len(fila) > 1:
                ws[f'B{i}'] = fila[1]
        
        ws.column_dimensions['A'].width = 30
        ws.column_dimensions['B'].width = 25
        
        wb.save(excel_path)
        
        archivo_oculto = recurso_absoluto(ARCHIVO_OCULTO)
        conn = sqlite3.connect(archivo_oculto)
        cursor = conn.cursor()
        
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS codigos_backup (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                codigo TEXT NOT NULL,
                fecha TEXT NOT NULL,
                fecha_exportacion TEXT NOT NULL
            )
        ''')
        
        fecha_exportacion = datetime.now().isoformat()
        for fila in datos:
            codigo = fila[0]
            fecha = fila[1] if len(fila) > 1 else fecha_exportacion
            cursor.execute('INSERT INTO codigos_backup (codigo, fecha, fecha_exportacion) VALUES (?, ?, ?)',
                (codigo, fecha, fecha_exportacion)
            )
        
        conn.commit()
        conn.close()
        
        try:
            if os.name == 'nt':
                import ctypes
                FILE_ATTRIBUTE_HIDDEN = 0x02
                ctypes.windll.kernel32.SetFileAttributesW(archivo_oculto, FILE_ATTRIBUTE_HIDDEN)
        except Exception:
            pass
            
        return True
        
    except Exception as e:
        print(f"Error exportando Excel: {e}")
        return False
# ---------- FUNCIÓN PARA LIMPIAR ARCHIVOS AL INICIAR ----------
def verificar_y_limpiar_archivos_al_inicio():
    """Verifica y limpia los archivos al iniciar el programa si es necesario"""
    try:
        print("🧹 Verificando archivos al inicio...")
        
        # Limpiar archivo CSV histórico si es necesario
        archivo_csv = recurso_absoluto(ARCHIVO_CODIGOS)
        limpiar_archivo_si_es_necesario(archivo_csv, MAX_REGISTROS_CSV)
        
        # Limpiar archivo Excel de escaneos continuos si es necesario
        archivo_excel = recurso_absoluto(ARCHIVO_ESCANEOS)
        limpiar_excel_si_es_necesario(archivo_excel, MAX_REGISTROS_EXCEL)
        
        print("✅ Verificación de archivos completada")
        
    except Exception as e:
        print(f"❌ Error en verificación inicial de archivos: {e}")
# ---------- FUNCIONES PARA GUARDAR Y CARGAR SESIÓN (MODIFICADAS PARA SQLite) ----------
def crear_tabla_sesion_db():
    """Crea la tabla de sesión en la base de datos si no existe"""
    try:
        archivo_path = recurso_absoluto(ARCHIVO_SESION)
        conn = sqlite3.connect(archivo_path)
        cursor = conn.cursor()
        
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS sesion_actual (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                codigo TEXT NOT NULL,
                parte_fija TEXT,
                meta INTEGER NOT NULL,
                fecha_guardado TEXT NOT NULL,
                orden INTEGER NOT NULL
            )
        ''')
        
        conn.commit()
        conn.close()
        print("✅ Tabla de sesión creada/verificada en la base de datos")
    except Exception as e:
        print(f"❌ Error creando tabla de sesión: {e}")

def guardar_sesion_actual(codigos, parte_fija, meta):
    """Guarda la sesión actual en la base de datos SQLite"""
    try:
        archivo_path = recurso_absoluto(ARCHIVO_SESION)
        
        # Crear conexión y tabla si no existe
        conn = sqlite3.connect(archivo_path)
        cursor = conn.cursor()
        
        # Crear tabla si no existe
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS sesion_actual (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                codigo TEXT NOT NULL,
                parte_fija TEXT,
                meta INTEGER NOT NULL,
                fecha_guardado TEXT NOT NULL,
                orden INTEGER NOT NULL
            )
        ''')
        
        # Limpiar sesión anterior
        cursor.execute('DELETE FROM sesion_actual')
        
        # Insertar nueva sesión
        fecha_guardado = datetime.now().isoformat()
        for i, codigo in enumerate(codigos):
            cursor.execute(
                'INSERT INTO sesion_actual (codigo, parte_fija, meta, fecha_guardado, orden) VALUES (?, ?, ?, ?, ?)',
                (codigo, parte_fija, meta, fecha_guardado, i)
            )
        
        conn.commit()
        conn.close()
        
        print(f"💾 Sesión guardada en DB: {len(codigos)} códigos, parte: {parte_fija}, meta: {meta}")
        return True
    except Exception as e:
        print(f"❌ Error guardando sesión en DB: {e}")
        return False

def cargar_sesion_guardada():
    """Carga la sesión guardada desde la base de datos SQLite"""
    try:
        archivo_path = recurso_absoluto(ARCHIVO_SESION)
        
        if not os.path.exists(archivo_path):
            print("📭 No existe archivo de sesión en DB")
            return None, None, 0
        
        conn = sqlite3.connect(archivo_path)
        cursor = conn.cursor()
        
        # Verificar si la tabla existe
        cursor.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='sesion_actual'")
        tabla_existe = cursor.fetchone()
        
        if not tabla_existe:
            conn.close()
            print("📭 No existe tabla de sesión en DB")
            return None, None, 0
        
        # Obtener información de la sesión
        cursor.execute('SELECT DISTINCT parte_fija, meta FROM sesion_actual LIMIT 1')
        info_sesion = cursor.fetchone()
        
        if not info_sesion:
            conn.close()
            print("📭 No hay datos de sesión en DB")
            return None, None, 0
        
        parte_fija, meta = info_sesion
        
        # Obtener códigos en orden
        cursor.execute('SELECT codigo FROM sesion_actual ORDER BY orden')
        filas = cursor.fetchall()
        codigos = [fila[0] for fila in filas if fila[0]]
        
        conn.close()
        
        print(f"📂 Sesión cargada desde DB: {len(codigos)} códigos, parte: {parte_fija}, meta: {meta}")
        return codigos, parte_fija, meta
        
    except Exception as e:
        print(f"❌ Error cargando sesión desde DB: {e}")
        return None, None, 0

def eliminar_sesion_guardada():
    """Elimina la sesión guardada de la base de datos"""
    try:
        archivo_path = recurso_absoluto(ARCHIVO_SESION)
        
        if os.path.exists(archivo_path):
            conn = sqlite3.connect(archivo_path)
            cursor = conn.cursor()
            
            # Verificar si la tabla existe
            cursor.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='sesion_actual'")
            tabla_existe = cursor.fetchone()
            
            if tabla_existe:
                cursor.execute('DELETE FROM sesion_actual')
                conn.commit()
                print("🗑️ Sesión eliminada de la base de datos")
            
            conn.close()
            return True
    except Exception as e:
        print(f"❌ Error eliminando sesión de DB: {e}")
    return False

def verificar_contenido_sesion_db():
    """Función de diagnóstico para verificar el contenido de la sesión en DB"""
    try:
        archivo_path = recurso_absoluto(ARCHIVO_SESION)
        
        if not os.path.exists(archivo_path):
            print("🔍 DIAGNÓSTICO: No existe archivo de sesión DB")
            return False
        
        conn = sqlite3.connect(archivo_path)
        cursor = conn.cursor()
        
        # Verificar tablas existentes
        cursor.execute("SELECT name FROM sqlite_master WHERE type='table'")
        tablas = cursor.fetchall()
        print(f"🔍 DIAGNÓSTICO: Tablas en DB: {tablas}")
        
        # Verificar si existe la tabla de sesión
        cursor.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='sesion_actual'")
        tabla_sesion = cursor.fetchone()
        
        if not tabla_sesion:
            print("🔍 DIAGNÓSTICO: No existe tabla 'sesion_actual'")
            conn.close()
            return False
        
        # Contar registros en sesión
        cursor.execute('SELECT COUNT(*) FROM sesion_actual')
        count = cursor.fetchone()[0]
        print(f"🔍 DIAGNÓSTICO: {count} registros en tabla 'sesion_actual'")
        
        # Mostrar algunos registros
        if count > 0:
            cursor.execute('SELECT codigo, parte_fija, meta FROM sesion_actual LIMIT 5')
            registros = cursor.fetchall()
            print(f"🔍 DIAGNÓSTICO: Primeros registros: {registros}")
        
        conn.close()
        return count > 0
        
    except Exception as e:
        print(f"❌ Error en diagnóstico DB: {e}")
        return False

def buscar_reseteos_en_codigo():
    """Busca en el código dónde se podría estar reseteando la sesión"""
    puntos_reseteo = [
        "Función: resetear_sesion_completo",  # Reset manual
        "Función: resetear",  # Reset automático después de imprimir
        "Función: eliminar_sesion_guardada",  # Eliminación directa
        "Llamada a os.remove",  # Eliminación de archivos
        "DELETE FROM sesion_actual",  # SQL DELETE
        "codigos.clear()",  # Limpieza de lista,
    ]
    
    print("🔍 PUNTOS DONDE SE PODRÍA ESTAR RESETEANDO LA SESIÓN:")
    for punto in puntos_reseteo:
        print(f"   - {punto}")

def guardar_escaneo_continuo(codigo, parte_fija=None):
    """Guarda cada código escaneado en un archivo Excel separado para registro continuo"""
    try:
        archivo_path = recurso_absoluto(ARCHIVO_ESCANEOS)
        
        # Verificar y limpiar Excel antes de agregar nuevo registro
        limpiar_excel_si_es_necesario(archivo_path, MAX_REGISTROS_EXCEL)
        
        # Verificar si el archivo existe
        if os.path.exists(archivo_path):
            # Cargar archivo existente
            df_existente = pd.read_excel(archivo_path)
        else:
            # Crear nuevo DataFrame
            df_existente = pd.DataFrame(columns=['Código', 'Parte_Fija', 'Fecha_Hora'])
        
        # Agregar nuevo código
        nuevo_registro = pd.DataFrame({
            'Código': [codigo],
            'Parte_Fija': [parte_fija if parte_fija else 'No detectada'],
            'Fecha_Hora': [datetime.now().isoformat()]
        })
        
        df_final = pd.concat([df_existente, nuevo_registro], ignore_index=True)
        
        # Guardar en Excel
        with pd.ExcelWriter(archivo_path, engine='openpyxl') as writer:
            df_final.to_excel(writer, index=False, sheet_name='Escaneos_Continuos')
            
            # Formato
            workbook = writer.book
            worksheet = writer.sheets['Escaneos_Continuos']
            
            # Encabezados en negrita
            for cell in ['A1', 'B1', 'C1']:
                worksheet[cell].font = Font(bold=True)
                worksheet[cell].fill = PatternFill(start_color="DDDDDD", end_color="DDDDDD", fill_type="solid")
            
            # Ajustar anchos de columna
            worksheet.column_dimensions['A'].width = 30
            worksheet.column_dimensions['B'].width = 25
            worksheet.column_dimensions['C'].width = 25
        
        print(f"📝 Escaneo guardado en continuo: {codigo}")
        return True
        
    except Exception as e:
        print(f"❌ Error guardando escaneo continuo: {e}")
        return False

# ---------- CLASE MOUSE APP SEPARADA ----------
class MouseApp:
    def __init__(self, parent=None, control_visibilidad=None):
        self.df = None
        self.lista_codigos = []
        self.excel_path = recurso_absoluto('Etiqueta AUDI interna.xls')
        self.columna_codigos = 'Codigo cliente'
        self.control_visibilidad = control_visibilidad
        self.letrero_temporal = None
        
        # NUEVAS VARIABLES PARA PARPADEO DE BORDES
        self.parpadeando = False
        self.parpadeo_activo = False
        self.colores_borde_mouse = ['#2196F3', '#2196F3']  # Azul, Amarillo
        self.grosor_borde_mouse = [4, 10]  # Grosor variable
        
        self.inicializar_datos()
        self.crear_ventana_mouse(parent)
        self.letrero_temporal = None
        self.texto_original = "¡ESCANEA EL NÚMERO DE PARTE A TRABAJAR!\nEl borde parpadeante te indica dónde"
        self.texto_parte_cargada = "✅ Número de Parte Cargado"
        
        # INICIAR PARPADEO AL CREAR LA VENTANA
        self.root_mouse.after(500, self.iniciar_parpadeo_mouse) #PARPADEO-VISIBLE
#FUNCION DE PARPADEO 
    def iniciar_parpadeo_mouse(self):
        """Inicia el efecto de parpadeo para el borde de MOUSE"""
        if not self.parpadeo_activo:
            self.parpadeo_activo = True
            self.parpadeando = True
            self.ejecutar_parpadeo_mouse()
            print("🖱️ INICIANDO PARPADEO DE BORDE EN MOUSE")

    def detener_parpadeo_mouse(self):
        """Detiene el efecto de parpadeo para el borde de MOUSE"""
        self.parpadeo_activo = False
        self.parpadeando = False
        # Restaurar borde normal
        try:
            self.entrada_mouse.config(
                highlightbackground='SystemButtonFace', 
                highlightcolor='SystemButtonFace',
                highlightthickness=1
            )
            print("⏹️ DETENIENDO PARPADEO DE BORDE EN MOUSE")
        except:
            pass

    def ejecutar_parpadeo_mouse(self):
        """Ejecuta el efecto de parpadeo para el borde de MOUSE"""
        if not self.parpadeo_activo or not self.entrada_mouse.winfo_exists():
            return

        if self.parpadeando:
            # Estado 1 - borde azul grueso
            color = self.colores_borde_mouse[0]  # Azul
            grosor = self.grosor_borde_mouse[1]  # 8px (grueso)
        else:
            # Estado 2 - borde amarillo menos grueso
            color = self.colores_borde_mouse[1]  # Amarillo
            grosor = self.grosor_borde_mouse[0]  # 4px (menos grueso)
        
        # Aplicar borde con efecto de parpadeo
        self.entrada_mouse.config(
            highlightbackground=color,
            highlightcolor=color,
            highlightthickness=grosor
        )
        
        self.parpadeando = not self.parpadeando
        # Parpadeo más rápido (500ms = medio segundo)
        self.root_mouse.after(500, self.ejecutar_parpadeo_mouse)
#FINN DE TERMINO DE PARPADEO    
    def mostrar_letrero_mouse(self, mensaje, duracion=2500):
        """Muestra letrero temporal para operaciones de mouse"""
        # Crear letrero temporal si no existe
        if not self.letrero_temporal:
            self.letrero_temporal = LetreroTemporal(self.root_mouse)
        
        return self.letrero_temporal.mostrar_letrero(mensaje, duracion)

        
    def inicializar_datos(self):
        try:
            # Buscar archivo automáticamente
            db_path = encontrar_archivo_datos()
            
            if not db_path:
                print("❌ No se pudo encontrar ningún archivo de datos")
                # Crear un DataFrame vacío pero funcional
                self.df = pd.DataFrame(columns=['Codigo cliente', 'STD Pack'])
                self.lista_codigos = []
                
                # Mostrar mensaje informativo
                messagebox.showwarning(
                    "Archivo no encontrado", 
                    "No se encontró el archivo 'Etiqueta AUDI interna.xls'\n\n"
                    "El programa funcionará, pero no podrá buscar códigos en la base de datos.\n"
                    "Asegúrese de que el archivo esté en la misma carpeta que el ejecutable."
                )
                return

            print(f"📁 Cargando archivo: {db_path}")

            # Detectar el tipo de archivo
            _, extension = os.path.splitext(db_path)
            extension = extension.lower()

            if extension in ['.xls', '.xlsx']:
                # Es un archivo Excel
                self.df = pd.read_excel(db_path)
                print(f"✅ Archivo Excel cargado: {db_path}")
                
            elif extension in ['.db', '.sqlite', '.sqlite3']:
                # Es una base de datos SQLite
                conn = sqlite3.connect(db_path)
                cursor = conn.cursor()
                
                # Obtener nombres de tablas
                cursor.execute("SELECT name FROM sqlite_master WHERE type='table';")
                tablas = cursor.fetchall()
                
                if tablas:
                    tabla_nombre = tablas[0][0]  # Usar la primera tabla
                    self.df = pd.read_sql_query(f"SELECT * FROM {tabla_nombre}", conn)
                    print(f"✅ Base de datos cargada: {db_path}, tabla: {tabla_nombre}")
                else:
                    print("Advertencia: No se encontraron tablas en la base de datos")
                    self.df = pd.DataFrame()
                    
                conn.close()
                
            else:
                # Detección automática
                try:
                    self.df = pd.read_excel(db_path)
                    print(f"✅ Archivo Excel detectado automáticamente: {db_path}")
                except:
                    try:
                        conn = sqlite3.connect(db_path)
                        cursor = conn.cursor()
                        cursor.execute("SELECT name FROM sqlite_master WHERE type='table';")
                        tablas = cursor.fetchall()
                        
                        if tablas:
                            tabla_nombre = tablas[0][0]
                            self.df = pd.read_sql_query(f"SELECT * FROM {tabla_nombre}", conn)
                            print(f"✅ Base de datos detectada automáticamente: {db_path}")
                        conn.close()
                    except Exception as e:
                        print(f"Error en detección automática: {e}")
                        self.df = pd.DataFrame()

            # Buscar la columna de códigos (flexible con el nombre)
            columnas_posibles = ['Codigo cliente', 'Código cliente', 'Codigo', 'Código', 'codigo_cliente']
            columna_encontrada = None
            
            for columna in columnas_posibles:
                if columna in self.df.columns:
                    columna_encontrada = columna
                    break
            
            if columna_encontrada:
                self.columna_codigos = columna_encontrada
                self.lista_codigos = self.df[self.columna_codigos].astype(str).tolist()
                print(f"✅ {len(self.lista_codigos)} códigos cargados de la columna '{columna_encontrada}'")
            else:
                self.lista_codigos = []
                if not self.df.empty:
                    print(f"Advertencia: No se encontró columna de códigos. Columnas disponibles: {list(self.df.columns)}")
                else:
                    print("Advertencia: DataFrame vacío")
                
        except Exception as e:
            print(f"Error inicializando datos: {e}")
            import traceback
            traceback.print_exc()
            self.df = pd.DataFrame()
            self.lista_codigos = []

    def crear_ventana_mouse(self, parent):
        self.root_mouse = tk.Toplevel(parent)
        self.root_mouse.title("MOUSE SCAN APP")
        self.root_mouse.geometry("780x585+0+420") #MOUSE
        self.root_mouse.overrideredirect(True)
        self.root_mouse.attributes("-topmost", True)
        self.root_mouse.protocol("WM_DELETE_WINDOW", self.intentar_cerrar_mouse)
        self.root_mouse.resizable(False, False)
        self.root_mouse.configure(bg="SystemButtonFace")
        
        self.texto_original = "¡ESCANEA EL NÚMERO DE PARTE A TRABAJAR!\nEl borde parpadeante te indica dónde"
        self.texto_parte_cargada = "✅ Número de Parte Cargado"


        # Frame para icono y texto
        frame_instruccion = tk.Frame(self.root_mouse, bg="SystemButtonFace")
        frame_instruccion.pack(pady=60)

        # Texto instructivo (arriba)
        self.etiqueta_principal = ttk.Label(
            frame_instruccion,
            text=self.texto_original,
            font=("Segoe UI", 22, "bold"),
            foreground="#d32f2f",
            background="SystemButtonFace",
            justify="center"
        )
        self.etiqueta_principal.pack(side="top", pady=(0, 10))

        # Icono (abajo) - HACERLO ACCESIBLE
        self.label_icono = ttk.Label(
            frame_instruccion,
            text="👇",  # Icono inicial: mano apuntando abajo
            font=("Segoe UI", 40),
            background="SystemButtonFace"
        )
        self.label_icono.pack(side="top")

        self.entrada_mouse = tk.Entry(
            self.root_mouse, 
            font=("Consolas", 30),
            relief="flat",
            highlightbackground='SystemButtonFace',
            highlightcolor='SystemButtonFace',
            highlightthickness=1,
            bg='white',
            fg='black'
        )
        self.entrada_mouse.pack(ipady=5, padx=20, fill="x", pady=(20, 0))

        self.entrada_mouse.focus()
        self.entrada_mouse.focus_force()
        self.entrada_mouse.bind("<Return>", self.procesar_codigo)

        self.resultado_mouse = ttk.Label(self.root_mouse, text="", font=("Segoe UI", 30), foreground="blue")
        self.resultado_mouse.pack(pady=10)

        threading.Thread(target=self.observar_estado_bloqueo, daemon=True).start()

    def mostrar_alerta_parte_no_encontrada(self, codigo):
        """Muestra alerta cuando no se encuentra el código de parte en la base de datos"""
        ventana_alerta = tk.Toplevel(self.root_mouse)
        ventana_alerta.title("❌ CÓDIGO NO ENCONTRADO")
        ventana_alerta.geometry("600x400+500+300")
        ventana_alerta.configure(bg='#fff3cd')
        ventana_alerta.attributes("-topmost", True)
        ventana_alerta.resizable(False, False)
        
        ventana_alerta.grab_set()
        ventana_alerta.focus_force()
        
        frame_principal = tk.Frame(ventana_alerta, bg='#fff3cd', padx=25, pady=25)
        frame_principal.pack(fill="both", expand=True)
        
        # Icono de advertencia
        icono_label = tk.Label(frame_principal, text="⚠️", font=("Arial", 32), 
                              bg='#fff3cd', fg='#856404')
        icono_label.pack(pady=(0, 15))
        
        # Título
        titulo_label = tk.Label(frame_principal, text="CÓDIGO NO ENCONTRADO", 
                              font=("Segoe UI", 18, "bold"), 
                              bg='#fff3cd', fg='#856404')
        titulo_label.pack(pady=(0, 20))
        
        # Mensaje principal
        mensaje_label = tk.Label(frame_principal, 
                               text=f"No se encontró el código en la base de datos:\n\n"
                                    f"📋 CÓDIGO ESCANEADO: {codigo}\n\n"
                                    f"🔍 El código no existe en la base de datos 'Etiqueta AUDI interna.xls'\n\n"
                                    f"📝 Verifique que el código sea correcto o contacte al administrador.",
                               font=("Segoe UI", 12), 
                               bg='#fff3cd', fg='#333333',
                               justify="left", wraplength=500)
        mensaje_label.pack(pady=(0, 25))
        
        def cerrar_alerta():
            ventana_alerta.destroy()
            self.entrada_mouse.delete(0, tk.END)
            self.entrada_mouse.focus()
        
        btn_ok = tk.Button(frame_principal, text="ENTENDIDO", 
                         command=cerrar_alerta,
                         font=("Segoe UI", 12, "bold"),
                         bg="#856404", fg="white",
                         padx=30, pady=10,
                         relief="flat")
        btn_ok.pack(pady=10)
        btn_ok.focus()
        
        ventana_alerta.bind("<Return>", lambda e: cerrar_alerta())
        ventana_alerta.lift()
        ventana_alerta.attributes('-topmost', True)
        
        try:
            import winsound
            winsound.MessageBeep(winsound.MB_ICONEXCLAMATION)
        except:
            pass

    def limpiar_codigo(self, texto):
        # Primero extraer solo la parte del código de producto
        texto = texto.upper()
        
        # Buscar el patrón específico del código de producto (12 caracteres: 8MA867244VU5)
        patron_codigo = r'(8M[ABCMS]\d{6}[A-Z0-9]{3})'
        match = re.search(patron_codigo, texto)
        
        if match:
            codigo_correcto = match.group(1)
            print(f"✅ Código limpio exacto: {codigo_correcto}")
            return codigo_correcto
        
        # Si no encuentra el patrón exacto, buscar en texto sin espacios
        texto_sin_espacios = texto.replace(" ", "")
        match_sin_espacios = re.search(patron_codigo, texto_sin_espacios)
        if match_sin_espacios:
            codigo_correcto = match_sin_espacios.group(1)
            print(f"✅ Código limpio exacto (sin espacios): {codigo_correcto}")
            return codigo_correcto
        
        # Buscar patrón flexible (11-14 caracteres)
        patron_flexible = r'(8M[ABCMS]\d{6}[A-Z0-9]{2,4})'
        match_flexible = re.search(patron_flexible, texto_sin_espacios)
        if match_flexible:
            codigo_flexible = match_flexible.group(1)
            # Si es más largo de 12 caracteres, truncar a 12
            if len(codigo_flexible) > 12:
                codigo_flexible = codigo_flexible[:12]
            print(f"✅ Código limpio flexible: {codigo_flexible}")
            return codigo_flexible
        
        # Fallback: buscar cualquier código que empiece con 8M
        fallback = re.findall(r'8M[A-Z0-9]{9,}', texto_sin_espacios)
        if fallback:
            # Tomar solo los primeros 12 caracteres máximo
            codigo_fallback = fallback[0][:12]
            print(f"✅ Código limpio fallback: {codigo_fallback}")
            return codigo_fallback
        
        return texto_sin_espacios

    def formatear_codigo(self, codigo):
        # Si el código ya está en el formato correcto, no hacer nada
        if ' ' in codigo:
            return codigo
            
        # Buscar el patrón completo
        pattern = re.match(r'(8M[ABCMS])(\d{3})(\d{3})([A-Z0-9]{2,5})', codigo)
        if pattern:
            partes = list(filter(None, pattern.groups()))
            if len(partes) == 4:
                return f"{partes[0]} {partes[1]} {partes[2]} {partes[3]}"
            elif len(partes) == 3:
                return f"{partes[0]} {partes[1]} {partes[2]}"
            else:
                return ' '.join(partes)
        return codigo

    def buscar_mejor_codigo(self, codigo_limpio):
        # Verificar si la lista de códigos está vacía
        if not self.lista_codigos:
            print("❌ Lista de códigos vacía - base de datos no cargada")
            return None
        
        try:
            codigo_busqueda = self.normalizar_codigo_para_busqueda(codigo_limpio)
            print(f"🔍 Buscando: '{codigo_busqueda}'")
            
            # PRIMERO: Buscar coincidencia EXACTA
            for i, codigo_lista in enumerate(self.lista_codigos):
                if codigo_busqueda == codigo_lista:
                    print(f"✅ Coincidencia EXACTA encontrada en posición {i} (fila {i+1})")
                    return self.procesar_coincidencia(i)
            
            # SEGUNDO: Buscar por COINCIDENCIA PARCIAL MÁS LARGA
            coincidencias = []
            for i, codigo_lista in enumerate(self.lista_codigos):
                # Calcular cuántos caracteres coinciden desde el inicio
                min_len = min(len(codigo_busqueda), len(codigo_lista))
                coincidencia_chars = 0
                for j in range(min_len):
                    if codigo_busqueda[j] == codigo_lista[j]:
                        coincidencia_chars += 1
                    else:
                        break
                
                # Si coinciden al menos 11 caracteres (umbral más alto)
                if coincidencia_chars >= 11:
                    coincidencias.append((i, codigo_lista, coincidencia_chars))
            
            if coincidencias:
                # Ordenar por longitud de coincidencia (más larga primero)
                coincidencias.sort(key=lambda x: x[2], reverse=True)
                mejor_i, mejor_codigo, mejor_chars = coincidencias[0]
                print(f"✅ Mejor coincidencia parcial: '{mejor_codigo}' en posición {mejor_i} - {mejor_chars} chars coincidentes")
                
                # Si hay múltiples coincidencias con la misma longitud, mostrar todas
                if len(coincidencias) > 1:
                    print(f"📋 Todas las coincidencias encontradas:")
                    for i, codigo, chars in coincidencias:
                        print(f"   Posición {i}: '{codigo}' ({chars} chars coincidentes)")
                
                return self.procesar_coincidencia(mejor_i)
            
            # TERCERO: Solo como último recurso usar fuzzy matching con threshold MUY ALTO
            resultado = process.extractOne(codigo_busqueda, self.lista_codigos)
            
            if resultado is None:
                print("❌ No se encontraron coincidencias")
                return None
                
            mejor_match, score = resultado
            
            print(f"🎯 Mejor match fuzzy: '{mejor_match}' (Score: {score})")
            
            # Solo aceptar si el score es MUY alto (98% o más) para evitar falsos positivos
            if score >= 98:
                for i, codigo_lista in enumerate(self.lista_codigos):
                    if codigo_lista == mejor_match:
                        print(f"✅ Coincidencia FUZZY aceptada en posición {i} (fila {i+1})")
                        return self.procesar_coincidencia(i)
                print(f"❌ Score {score} es demasiado bajo, se requiere 98% o más")
            else:
                print(f"❌ Score {score} es demasiado bajo, se requiere 98% o más")
            
            # SI LLEGA AQUÍ, NO SE ENCONTRÓ NINGUNA COINCIDENCIA VÁLIDA
            print(f"🚫 Código no encontrado en la base de datos: {codigo_busqueda}")
            return None
            
        except Exception as e:
            print(f"❌ Error en buscar_mejor_codigo: {e}")
            return None

    def normalizar_codigo_para_busqueda(self, codigo):
        """Normaliza códigos para búsqueda, manejando espacios variables"""
        # Remover todos los espacios
        codigo_limpio = re.sub(r'\s+', '', str(codigo).upper())
        
        # Para códigos del Excel, pueden venir con espacios internos
        # Asegurarnos de que esté en formato compacto
        return codigo_limpio

    def buscar_mejor_codigo(self, codigo_limpio):
        # Verificar si la lista de códigos está vacía
        if not self.lista_codigos:
            return None
        
        try:
            codigo_busqueda = self.normalizar_codigo_para_busqueda(codigo_limpio)
            print(f"🔍 Buscando: '{codigo_busqueda}'")
            print(f"📋 En lista: {self.lista_codigos}")
            
            # PRIMERO: Buscar coincidencia EXACTA (más específica)
            for i, codigo_lista in enumerate(self.lista_codigos):
                if codigo_busqueda == codigo_lista:
                    print(f"✅ Coincidencia EXACTA encontrada en posición {i} (fila {i+1})")
                    return self.procesar_coincidencia(i)
            
            # SEGUNDO: Buscar por COINCIDENCIA PARCIAL MÁS LARGA
            # Encontrar todas las coincidencias y tomar la más larga/completa
            coincidencias = []
            for i, codigo_lista in enumerate(self.lista_codigos):
                # Calcular cuántos caracteres coinciden desde el inicio
                min_len = min(len(codigo_busqueda), len(codigo_lista))
                coincidencia_chars = 0
                for j in range(min_len):
                    if codigo_busqueda[j] == codigo_lista[j]:
                        coincidencia_chars += 1
                    else:
                        break
                
                # Si coinciden al menos 9 caracteres (parte principal)
                if coincidencia_chars >= 13:
                    coincidencias.append((i, codigo_lista, coincidencia_chars))
            
            if coincidencias:
                # Ordenar por longitud de coincidencia (más larga primero)
                coincidencias.sort(key=lambda x: x[2], reverse=True)
                mejor_i, mejor_codigo, mejor_chars = coincidencias[0]
                print(f"✅ Mejor coincidencia parcial: '{mejor_codigo}' en posición {mejor_i} (fila {mejor_i+1}) - {mejor_chars} chars coincidentes")
                
                # Si hay múltiples coincidencias con la misma longitud, mostrar todas
                if len(coincidencias) > 1:
                    print(f"📋 Todas las coincidencias encontradas:")
                    for i, codigo, chars in coincidencias:
                        print(f"   Posición {i}: '{codigo}' ({chars} chars coincidentes)")
                
                return self.procesar_coincidencia(mejor_i)
            
            # TERCERO: Solo como último recurso usar fuzzy matching con threshold alto
            resultado = process.extractOne(codigo_busqueda, self.lista_codigos)
            
            if resultado is None:
                print("❌ No se encontraron coincidencias")
                return None
                
            mejor_match, score = resultado
            
            print(f"🎯 Mejor match fuzzy: '{mejor_match}' (Score: {score})")
            
            # Solo aceptar si el score es muy alto (95% o más)
            if score >= 95:
                for i, codigo_lista in enumerate(self.lista_codigos):
                    if codigo_lista == mejor_match:
                        print(f"✅ Coincidencia FUZZY aceptada en posición {i} (fila {i+1})")
                        return self.procesar_coincidencia(i)
                print(f"❌ Score {score} es demasiado bajo, se requiere 95% o más")
            else:
                print(f"❌ Score {score} es demasiado bajo, se requiere 95% o más")
            
            return None
            
        except Exception as e:
            print(f"❌ Error en buscar_mejor_codigo: {e}")
            return None

    def procesar_coincidencia(self, index):
        """Procesa una coincidencia encontrada"""
        try:
            # VERIFICAR QUE EL ÍNDICE SEA VÁLIDO
            if index < 0 or index >= len(self.df):
                print(f"❌ Índice inválido: {index}")
                return None
                
            print(f"📊 Procesando fila {index+1} del DataFrame")
            print(f"📋 DataFrame tiene {len(self.df)} filas")
            
            std_pack = None
            try:
                std_pack_raw = self.df.iloc[index]['STD Pack']
                if pd.isna(std_pack_raw):
                    std_pack = None
                    print(f"⚠️ STD Pack está vacío en fila {index+1}")
                else:
                    try:
                        std_pack = int(std_pack_raw)
                        print(f"📦 STD Pack encontrado: {std_pack}")
                    except Exception as e:
                        std_pack = std_pack_raw
                        print(f"📦 STD Pack (no numérico): {std_pack}")
            except Exception as e:
                print(f"⚠️ Error obteniendo STD Pack: {e}")
                std_pack = None

            # Guardar meta value
            try:
                if std_pack is not None:
                    meta_path = recurso_absoluto("meta_value.txt")
                    with open(meta_path, "w", encoding="utf-8") as f:
                        f.write(str(std_pack))
                    print(f"💾 STD Pack guardado: {std_pack}")
                else:
                    if os.path.exists("meta_value.txt"):
                        os.remove("meta_value.txt")
                        print("📦 STD Pack removido (no disponible)")
            except Exception as e:
                print(f"⚠️ Error guardando meta value: {e}")

            return index + 1  # +1 porque Excel usa base 1
            
        except Exception as e:
            print(f"❌ Error procesando coincidencia: {e}")
            return None

    def extraer_parte_principal(self, codigo):
        """Extrae la parte principal del código (sin el sufijo final)"""
        # Patrón: 8M[A-C] + 6 dígitos
        patron = r'(8M[ABCMS]\d{6})'
        match = re.match(patron, codigo)
        if match:
            return match.group(1)
        
        # Si no coincide el patrón, tomar primeros 9 caracteres
        if len(codigo) >= 9:
            return codigo[:9]
        
        return codigo

    def verificar_posiciones(self, codigo_buscado):
        """Función de debug para verificar posiciones"""
        codigo_busqueda = self.normalizar_codigo_para_busqueda(codigo_buscado)
        parte_principal = self.extraer_parte_principal(codigo_busqueda)
        
        print(f"🔍 VERIFICACIÓN DE POSICIONES:")
        print(f"   Código buscado: '{codigo_buscado}'")
        print(f"   Código normalizado: '{codigo_busqueda}'")
        print(f"   Parte principal: '{parte_principal}'")
        
        coincidencias = []
        for i, codigo_lista in enumerate(self.lista_codigos):
            parte_lista = self.extraer_parte_principal(codigo_lista)
            if parte_principal == parte_lista:
                coincidencias.append((i, codigo_lista))
        
        print(f"   Coincidencias encontradas: {len(coincidencias)}")
        for pos, codigo in coincidencias:
            print(f"     Posición {pos}: '{codigo}' (fila {pos+1})")
        
        return coincidencias

    def buscar_por_parte_fija(self, parte_fija):
        """Busca en la base de datos usando la parte fija cargada desde la sesión"""
        try:
            if not parte_fija or not self.lista_codigos:
                print("❌ No hay parte fija o lista de códigos vacía")
                return None
                
            # Normalizar la parte fija para búsqueda
            parte_fija_normalizada = self.normalizar_codigo_para_busqueda(parte_fija)
            print(f"🔍 Buscando por parte fija: '{parte_fija}' -> '{parte_fija_normalizada}'")
            
            # Buscar coincidencia exacta o parcial
            for i, codigo_lista in enumerate(self.lista_codigos):
                if parte_fija_normalizada in codigo_lista:
                    print(f"✅ Coincidencia encontrada en posición {i}: '{codigo_lista}'")
                    return self.procesar_coincidencia(i)
            
            # Si no encuentra coincidencia exacta, buscar con fuzzy matching
            resultado = process.extractOne(parte_fija_normalizada, self.lista_codigos)
            if resultado and resultado[1] > 90:  # Score mayor a 90%
                mejor_match, score = resultado
                print(f"🎯 Mejor match fuzzy: '{mejor_match}' (Score: {score})")
                
                for i, codigo_lista in enumerate(self.lista_codigos):
                    if codigo_lista == mejor_match:
                        print(f"✅ Coincidencia FUZZY aceptada en posición {i} (fila {i+1})")
                        return self.procesar_coincidencia(i)
            
            print(f"❌ No se encontró coincidencia para parte fija: {parte_fija}")
            return None
            
        except Exception as e:
            print(f"❌ Error en buscar_por_parte_fija: {e}")
            return None

    def procesar_parte_fija_cargada(self, parte_fija):
        """Procesa la parte fija cargada desde la sesión y busca en la base de datos"""
        print(f"🔄 PROCESANDO PARTE FIJA CARGADA: {parte_fija}")
        
        # Mostrar letrero durante la búsqueda
        letrero_instance = self.mostrar_letrero_mouse("🔍 BUSCANDO PARTE FIJA EN BASE DE DATOS...")
        
        # ✅ OCULTAR VENTANA PEQUEÑA AL COMENZAR LA BÚSQUEDA
        self.ocultar_ventana_pequena()
        
        # DETENER PARPADEO DE MOUSE DURANTE LA BÚSQUEDA
        self.detener_parpadeo_mouse()
        
        # Buscar en la base de datos
        numero = self.buscar_por_parte_fija(parte_fija)
        
        # Cerrar letrero de búsqueda
        if letrero_instance:
            letrero_instance.cerrar_letrero()
        
        if numero is not None:
            print(f"🎯 Número encontrado para parte fija: Fila {numero}")
            
            # ✅ ACTUALIZAR ETIQUETA
            self.actualizar_etiqueta_principal("✅ Número de Parte Cargado")
            
            
            # Enviar a NiceLabel
            ok = self.enviar_a_nicelabel(numero)
            if ok:
                #self.resultado_mouse.config(text=f"✅ Etiqueta cargada: Fila", foreground="green")
                
                # Cambiar estado
                with open(recurso_absoluto("estado_bloqueo.txt"), "w", encoding="utf-8") as f:
                    f.write("IMPRESION_ACTIVA")
                
                self.enfocar_ventana_bloqueo()
                
                # ✅ RETORNAR ÉXITO - MOUSE PERMANECE SIN PARPADEO
                return True
            else:
                self.resultado_mouse.config(text="❌ No se pudo cargar la etiqueta", foreground="red")
                # REINICIAR PARPADEO DE MOUSE SI HUBO ERROR
                self.iniciar_parpadeo_mouse()
                self.mostrar_ventana_pequena()
                return False
        else:
            print(f"❌ No se encontró la parte fija en la base de datos: {parte_fija}")
            self.resultado_mouse.config(text="❌ Parte fija no encontrada en BD", foreground="red")
            # REINICIAR PARPADEO DE MOUSE SI NO SE ENCONTRÓ
            self.iniciar_parpadeo_mouse()
            self.mostrar_ventana_pequena()
            return False


    def procesar_codigo(self, event=None):
        codigo = self.entrada_mouse.get().strip()
        if not codigo:
            return

        print(f"📥 Código recibido: '{codigo}'")
        
        # DETENER PARPADEO DE MOUSE AL PROCESAR
        self.detener_parpadeo_mouse()
        
        # Mostrar letrero durante el procesamiento
        letrero_instance = self.mostrar_letrero_mouse("🔍 PROCESANDO CÓDIGO ESCANEADO...")
        
        # ✅ OCULTAR VENTANA PEQUEÑA AL COMENZAR A PROCESAR
        self.ocultar_ventana_pequena()
        
        codigo_limpio = self.limpiar_codigo(codigo)
        codigo_formateado = self.formatear_codigo(codigo_limpio)
        print(f"🔄 Código limpiado: '{codigo_limpio}', formateado: '{codigo_formateado}'")
        
        # VERIFICACIÓN DE DEBUG
        self.verificar_posiciones(codigo_formateado)
        
        numero = self.buscar_mejor_codigo(codigo_formateado)
        
        # Cerrar letrero de procesamiento
        if letrero_instance:
            letrero_instance.cerrar_letrero()

        if numero is not None:  # ✅ SOLO PROCESAR SI SE ENCONTRÓ UN NÚMERO VÁLIDO
            print(f"🎯 Número final enviado a NiceLabel: {numero}")
            ok = self.enviar_a_nicelabel(numero)
            if ok:
                # ✅ AGREGAR ESTA LÍNEA:
                self.establecer_parte_cargada()
                
                self.entrada_mouse.delete(0, tk.END)
                
                # DETECTAR Y ENVIAR PARTE FIJA AL BLOQUEO
                parte_fija = self.detectar_parte_fija(codigo)
                if hasattr(self, 'app_bloqueo') and self.app_bloqueo:
                    self.app_bloqueo.establecer_parte_fija_desde_mouse(parte_fija)
                
                # Cambiar estado
                with open(recurso_absoluto("estado_bloqueo.txt"), "w", encoding="utf-8") as f:
                    f.write("IMPRESION_ACTIVA")
                
                self.enfocar_ventana_bloqueo()
                
            else:
                self.resultado_mouse.config(text="❌ No se pudo enviar el código, Abre NiceLabel", foreground="red")
                # REINICIAR PARPADEO Y TEXTO ORIGINAL SI HUBO ERROR
                self.resetear_etiqueta_principal()
                self.mostrar_ventana_pequena()
        else:  # ✅ SI NO SE ENCONTRÓ EL CÓDIGO, MOSTRAR ALERTA
            #self.resultado_mouse.config(text="❌ Número de Parte no encontrado", foreground="red")
            # REINICIAR PARPADEO Y TEXTO ORIGINAL
            self.resetear_etiqueta_principal()
            self.mostrar_ventana_pequena()
            # Mostrar alerta de código no encontrado
            self.mostrar_alerta_parte_no_encontrada(codigo)
            self.entrada_mouse.delete(0, tk.END)  # ✅ LIMPIAR EL CAMPO

    def inicializar_datos(self):
        try:
            db_path = recurso_absoluto('Etiqueta AUDI interna.xls')
            
            # Verificar si el archivo existe
            if not os.path.exists(db_path):
                # Intentar con diferentes extensiones
                archivos_posibles = [
                    'Etiqueta AUDI interna.xls',
                    'Etiqueta AUDI interna.xlsx', 
                    'Etiqueta AUDI interna.db',
                    'Etiqueta AUDI interna.sqlite'
                ]
                
                for archivo in archivos_posibles:
                    ruta_alternativa = recurso_absoluto(archivo)
                    if os.path.exists(ruta_alternativa):
                        db_path = ruta_alternativa
                        print(f"✅ Archivo encontrado: {db_path}")
                        break
                else:
                    print("Advertencia: No se encontró ningún archivo de datos")
                    self.df = pd.DataFrame()
                    self.lista_codigos = []
                    return

            # Detectar el tipo de archivo
            _, extension = os.path.splitext(db_path)
            extension = extension.lower()

            if extension in ['.xls', '.xlsx']:
                # Es un archivo Excel
                self.df = pd.read_excel(db_path)
                print(f"✅ Archivo Excel cargado: {db_path}")
                
            elif extension in ['.db', '.sqlite', '.sqlite3']:
                # Es una base de datos SQLite
                conn = sqlite3.connect(db_path)
                cursor = conn.cursor()
                
                # Obtener nombres de tablas
                cursor.execute("SELECT name FROM sqlite_master WHERE type='table';")
                tablas = cursor.fetchall()
                
                if tablas:
                    tabla_nombre = tablas[0][0]  # Usar la primera tabla
                    self.df = pd.read_sql_query(f"SELECT * FROM {tabla_nombre}", conn)
                    print(f"✅ Base de datos cargada: {db_path}, tabla: {tabla_nombre}")
                else:
                    print("Advertencia: No se encontraron tablas en la base de datos")
                    self.df = pd.DataFrame()
                    
                conn.close()
                
            else:
                # Detección automática
                try:
                    self.df = pd.read_excel(db_path)
                    print(f"✅ Archivo Excel detectado automáticamente: {db_path}")
                except:
                    try:
                        conn = sqlite3.connect(db_path)
                        cursor = conn.cursor()
                        cursor.execute("SELECT name FROM sqlite_master WHERE type='table';")
                        tablas = cursor.fetchall()
                        
                        if tablas:
                            tabla_nombre = tablas[0][0]
                            self.df = pd.read_sql_query(f"SELECT * FROM {tabla_nombre}", conn)
                            print(f"✅ Base de datos detectada automáticamente: {db_path}")
                        conn.close()
                    except Exception as e:
                        print(f"Error en detección automática: {e}")
                        self.df = pd.DataFrame()

            # Buscar la columna de códigos (flexible con el nombre)
            columnas_posibles = ['Codigo cliente', 'Código cliente', 'Codigo', 'Código', 'codigo_cliente', 'Código Cliente']
            columna_encontrada = None
            
            for columna in columnas_posibles:
                if columna in self.df.columns:
                    columna_encontrada = columna
                    break
            
            if columna_encontrada:
                self.columna_codigos = columna_encontrada
                # Normalizar todos los códigos para búsqueda
                self.lista_codigos = [self.normalizar_codigo_para_busqueda(str(codigo)) 
                                    for codigo in self.df[self.columna_codigos]]
                print(f"✅ {len(self.lista_codigos)} códigos cargados de la columna '{columna_encontrada}'")
                print(f"📋 Códigos disponibles: {self.lista_codigos}")
            else:
                self.lista_codigos = []
                if not self.df.empty:
                    print(f"Advertencia: No se encontró columna de códigos. Columnas disponibles: {list(self.df.columns)}")
                else:
                    print("Advertencia: DataFrame vacío")
                
        except Exception as e:
            print(f"Error inicializando datos: {e}")
            import traceback
            traceback.print_exc()
            self.df = pd.DataFrame()
            self.lista_codigos = []

    def detectar_parte_fija(self, codigo):
        """Detecta la parte fija del código escaneado en MOUSE"""
        # Primero limpiar el código para quedarnos solo con la parte importante
        codigo_limpio = self.limpiar_codigo(codigo)
        print(f"🎯 Detectando parte fija de: '{codigo}' -> '{codigo_limpio}'")
        
        # Buscar el patrón específico: 8M[A-C/S] + 6 dígitos + 3 letras/números (como VU5, 4PK, MG6)
        patron = r'(8M[ABCMS]\d{6}[A-Z0-9]{3})'
        match = re.search(patron, codigo_limpio)
        
        if match:
            parte_fija = match.group(1)
            print(f"🎯 Parte fija detectada en MOUSE: {parte_fija}")
            return parte_fija
        
        # Si no encuentra el patrón de 3 caracteres, buscar con 2-4
        patron_flexible = r'(8M[ABCMS]\d{6}[A-Z0-9]{2,4})'
        match_flexible = re.search(patron_flexible, codigo_limpio)
        
        if match_flexible:
            parte_fija = match_flexible.group(1)
            print(f"🎯 Parte fija flexible detectada: {parte_fija}")
            return parte_fija
        
        # Si no encuentra el patrón completo, buscar solo la parte principal
        patron_principal = r'(8M[ABCMS]\d{6})'
        match_principal = re.search(patron_principal, codigo_limpio)
        
        if match_principal:
            parte_principal = match_principal.group(1)
            print(f"🎯 Parte principal detectada (fallback): {parte_principal}")
            return parte_principal
        
        # Fallback: tomar primeros 12 caracteres del código limpio (8MA867244VU5)
        if len(codigo_limpio) >= 12:
            parte_fija = codigo_limpio[:12]
            print(f"🎯 Parte fija fallback (12 chars): {parte_fija}")
            return parte_fija
        
        print(f"🎯 Parte fija usando código completo limpio: {codigo_limpio}")
        return codigo_limpio

    def resetear_etiqueta_principal(self):
        """Vuelve a mostrar el texto original de escaneo y el icono de mano abajo"""
        try:
            if hasattr(self, 'etiqueta_principal') and hasattr(self, 'texto_original'):
                self.etiqueta_principal.config(text=self.texto_original)
            
            # CAMBIAR ICONO A MANO ABAJO (👇)
            if hasattr(self, 'label_icono'):
                self.label_icono.config(text="👇", foreground="black")
            
            # REINICIAR PARPADEO AL RESETEAR
            self.iniciar_parpadeo_mouse()
            print("✅ Texto e icono resetados a estado inicial - Parpadeo reiniciado")
        except Exception as e:
            print(f"❌ Error reseteando etiqueta principal: {e}")

    def establecer_parte_cargada(self):
        """Establece el texto de parte cargada y cambia el icono a bien hecho"""
        try:
            if hasattr(self, 'etiqueta_principal') and hasattr(self, 'texto_parte_cargada'):
                self.etiqueta_principal.config(text=self.texto_parte_cargada)
            
            # CAMBIAR ICONO A MANO BIEN HECHO (👍) EN VERDE
            if hasattr(self, 'label_icono'):
                self.label_icono.config(text="👍", foreground="#4CAF50")  # Verde
            
            # DETENER PARPADEO
            self.detener_parpadeo_mouse()
            print("✅ Texto cambiado a 'Parte Cargada' - Icono de bien hecho - Parpadeo detenido")
        except Exception as e:
            print(f"❌ Error estableciendo parte cargada: {e}")


#Nuevo def
    def actualizar_etiqueta_principal(self, nuevo_texto):
        """Actualiza el texto principal de la ventana MOUSE"""
        try:
            if hasattr(self, 'etiqueta_principal'):
                self.etiqueta_principal.config(text=nuevo_texto)
                print(f"✅ Texto actualizado a: {nuevo_texto}")
        except Exception as e:
            print(f"❌ Error actualizando etiqueta principal: {e}")



    def procesar_parte_fija_cargada(self, parte_fija):
        """Procesa la parte fija cargada desde la sesión y busca en la base de datos"""
        print(f"🔄 PROCESANDO PARTE FIJA CARGADA: {parte_fija}")
        
        # Mostrar letrero durante la búsqueda
        letrero_instance = self.mostrar_letrero_mouse("🔍 BUSCANDO PARTE FIJA EN BASE DE DATOS...")
        
        # ✅ OCULTAR VENTANA PEQUEÑA AL COMENZAR LA BÚSQUEDA
        self.ocultar_ventana_pequena()
        
        # DETENER PARPADEO DE MOUSE DURANTE LA BÚSQUEDA
        self.detener_parpadeo_mouse()
        
        # Buscar en la base de datos
        numero = self.buscar_por_parte_fija(parte_fija)
        
        # Cerrar letrero de búsqueda
        if letrero_instance:
            letrero_instance.cerrar_letrero()
        
        if numero is not None:
            print(f"🎯 Número encontrado para parte fija: Fila {numero}")
            
            # ✅ ACTUALIZAR ETIQUETA PRINCIPAL
            self.actualizar_etiqueta_principal("✅ Número de Parte Cargado")
            
            # ✅ CAMBIAR ICONO A "BIEN HECHO" INMEDIATAMENTE
            self.establecer_parte_cargada()
            
            # Enviar a NiceLabel
            ok = self.enviar_a_nicelabel(numero)
            if ok:
                # ✅ CONFIRMAR QUE EL ICONO ESTÁ EN ESTADO CORRECTO
                print("✅ Etiqueta cargada en NiceLabel - Icono debería estar en 👍")
                
                # Cambiar estado
                with open(recurso_absoluto("estado_bloqueo.txt"), "w", encoding="utf-8") as f:
                    f.write("IMPRESION_ACTIVA")
                
                self.enfocar_ventana_bloqueo()
                
                # ✅ RETORNAR ÉXITO - MOUSE PERMANECE SIN PARPADEO
                return True
            else:
                self.resultado_mouse.config(text="❌ No se pudo cargar la etiqueta", foreground="red")
                # REINICIAR PARPADEO DE MOUSE SI HUBO ERROR
                self.iniciar_parpadeo_mouse()
                self.mostrar_ventana_pequena()
                return False
        else:
            print(f"❌ No se encontró la parte fija en la base de datos: {parte_fija}")
            self.resultado_mouse.config(text="❌ Parte fija no encontrada en BD", foreground="red")
            # REINICIAR PARPADEO DE MOUSE SI NO SE ENCONTRÓ
            self.iniciar_parpadeo_mouse()
            self.mostrar_ventana_pequena()
            return False


    def ocultar_ventana_pequena(self):
        """Oculta la ventana pequeña cuando se está procesando un código"""
        if hasattr(self, 'app_bloqueo') and hasattr(self.app_bloqueo, 'control_visibilidad'):
            if hasattr(self.app_bloqueo.control_visibilidad, 'ventana_pequena'):
                self.app_bloqueo.control_visibilidad.ventana_pequena.ocultar()
    
    def mostrar_ventana_pequena(self):
        """Muestra la ventana pequeña cuando está listo para escanear"""
        if hasattr(self, 'app_bloqueo') and hasattr(self.app_bloqueo, 'control_visibilidad'):
            if hasattr(self.app_bloqueo.control_visibilidad, 'ventana_pequena'):
                self.app_bloqueo.control_visibilidad.ventana_pequena.mostrar()           

    def obtener_hwnd_nicelabel(self):
        hwnd_result = None
        def callback(hwnd, _):
            nonlocal hwnd_result
            if hwnd_result:
                return
            if not win32gui.IsWindowVisible(hwnd):
                return
            titulo = win32gui.GetWindowText(hwnd).lower()
            if "nicelabel print" in titulo:
                hwnd_result = hwnd
        win32gui.EnumWindows(callback, None)
        return hwnd_result

    def enfocar_nicelabel(self):
        hwnd = self.obtener_hwnd_nicelabel()
        if hwnd:
            try:
                if win32gui.IsIconic(hwnd):
                    win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
                win32gui.SetForegroundWindow(hwnd)
                win32gui.BringWindowToTop(hwnd)
                time.sleep(0.5)
                return True
            except Exception:
                pass
        return False

    def enviar_con_doble_clic(self, numero):
            # Mostrar letrero antes de empezar
            letrero_instance = self.mostrar_letrero_mouse("🖱️ MOVIENDO MOUSE Y CARGANDO ETIQUETA EN NICELABEL...")
            
            if not self.enfocar_nicelabel():
                if letrero_instance:
                    letrero_instance.cerrar_letrero()
                return False

            # Operaciones de mouse con letrero visible
            pyautogui.moveTo(206, 1006, duration=0.3) #RATON
            time.sleep(0.2)

            pyautogui.click()
            time.sleep(0.2)
            pyautogui.click()
            time.sleep(0.2)

            pyautogui.press("delete")
            time.sleep(0.05)
            pyautogui.press("delete")
            time.sleep(0.1)
            pyautogui.write(str(numero))
            time.sleep(0.3)
            pyautogui.press("enter")
            time.sleep(0.3)
            pyautogui.press('tab', presses=1, interval=0.1)
            time.sleep(0.3)
            pyautogui.moveTo(206, 900, duration=0.3) #RATON
            time.sleep(0.2)
            pyautogui.click()
            time.sleep(0.2)
            pyautogui.click()
            time.sleep(0.2)

            # Cerrar letrero al finalizar
            if letrero_instance:
                letrero_instance.cerrar_letrero()
                
            return True

    def enviar_a_nicelabel(self, numero):
        """Envía a NiceLabel y al terminar muestra la ventana pequeña"""
        resultado = self.enviar_con_doble_clic(numero)
        
        # ✅ MOSTRAR VENTANA PEQUEÑA DESPUÉS DE ENVIAR A NICELABEL
        if resultado:
            # Pequeño delay antes de mostrar la ventana
            self.root_mouse.after(1000, self.mostrar_ventana_pequena)
        else:
            # Si hubo error, mostrar inmediatamente
            self.mostrar_ventana_pequena()
            
        return resultado

    def enfocar_ventana_bloqueo(self):
        def callback(hwnd, _):
            if "Escáner de Códigos" in win32gui.GetWindowText(hwnd):
                try:
                    if win32gui.IsIconic(hwnd):
                        win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
                    win32gui.SetForegroundWindow(hwnd)
                    win32gui.BringWindowToTop(hwnd)
                except Exception:
                    pass
        win32gui.EnumWindows(callback, None)

    def observar_estado_bloqueo(self):
        ruta = "estado_bloqueo.txt"
        estado_anterior = None

        while True:
            try:
                archivo_path = recurso_absoluto(ruta)
                if os.path.exists(archivo_path):
                    with open(archivo_path, "r", encoding="utf-8") as f:
                        estado = f.read().strip()

                    if estado != estado_anterior:
                        estado_anterior = estado

                        if estado == "IMPRESION_ACTIVA":
                            if self.root_mouse.winfo_exists():
                                self.root_mouse.after(0, self._desactivar_entrada_mouse)

                        elif estado == "MOUSE_ACTIVO":
                            if self.root_mouse.winfo_exists():
                                self.root_mouse.after(0, self._activar_entrada_mouse)
            except Exception:
                pass

            time.sleep(1)

    def _desactivar_entrada_mouse(self):
        try:
            self.entrada_mouse.config(state="disabled")
        except Exception:
            pass

    def _activar_entrada_mouse(self):
        try:
            self.entrada_mouse.config(state="normal")
            self.root_mouse.configure(bg="SystemButtonFace")
        except Exception:
            pass

    def intentar_cerrar_mouse(self):
        def validar():
            if entry.get() == CONTRASENA_CORRECTA:
                # ✅ GUARDAR SESIÓN ANTES DE CERRAR MOUSE
                if hasattr(self, 'app_bloqueo') and self.app_bloqueo and self.app_bloqueo.codigos:
                    print(f"💾 Guardando sesión desde MOUSE antes de cerrar: {len(self.app_bloqueo.codigos)} códigos")
                    guardar_sesion_actual(self.app_bloqueo.codigos, self.app_bloqueo.parte_fija, self.app_bloqueo.meta)
                
                # ✅ RESETEAR ETIQUETA ANTES DE CERRAR
                self.resetear_etiqueta_principal()
                
                ventana_cierre.destroy()
                self.root_mouse.destroy()
                os._exit(0)
            else:
                messagebox.showerror("Error", "Contraseña incorrecta")
                entry.delete(0, tk.END)
                entry.focus()

        ventana_cierre = tk.Toplevel(self.root_mouse)
        ventana_cierre.title("Cerrar MOUSE")
        ventana_cierre.geometry("330x150+600+400")
        ventana_cierre.grab_set()
        ventana_cierre.resizable(False, False)
        ventana_cierre.attributes("-topmost", True)

        label = ttk.Label(ventana_cierre, text="Ingresa la contraseña para cerrar la Aplicacion:")
        label.pack(pady=10)

        entry = ttk.Entry(ventana_cierre, show="*")
        entry.pack(padx=20, fill="x")
        entry.focus()
        entry.bind("<Return>", lambda e: validar())

        ttk.Button(ventana_cierre, text="Validar", command=validar).pack(pady=10)

# ---------- DETECTAR VENTANA ----------
def _titulo(hwnd):
    try:
        return win32gui.GetWindowText(hwnd)
    except:
      return ""

def ventana_nicelabel():
    hwnd_result = None
    def callback(hwnd, _):
        nonlocal hwnd_result
        if hwnd_result: return
        if not win32gui.IsWindowVisible(hwnd): return
        titulo = _titulo(hwnd).lower()
        if "nicelabel print" in titulo:
            hwnd_result = hwnd
    win32gui.EnumWindows(callback, None)
    return hwnd_result

def enfocar(hwnd):
    try:
        if hwnd:
            if win32gui.IsIconic(hwnd):
                win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
            win32gui.SetForegroundWindow(hwnd)
            win32gui.BringWindowToTop(hwnd)
            return True
    except Exception:
        pass
    return False

def imprimir_en_nicelabel(ventana_escaner=None):
    """Función de impresión con letrero temporal"""
    # Crear letrero temporal para esta operación
    temp_root = tk.Tk()
    temp_root.withdraw()
    letrero_temp = LetreroTemporal(temp_root)
    letrero_instance = letrero_temp.mostrar_letrero("🖨️ PREPARANDO IMPRESIÓN EN NICELABEL...", 3000)
    
    hwnd_nice = ventana_nicelabel()
    if hwnd_nice and enfocar(hwnd_nice):
        pyautogui.press('tab', presses=1, interval=0.1)
        time.sleep(0.2)
        pyautogui.press('enter')
        time.sleep(0.4)
        pyautogui.press('tab', presses=13, interval=0.1)
        time.sleep(0.2)
        
        # Ejecutar movimiento de mouse
        mover_mouse_y_doble_clic()

        if ventana_escaner:
            hwnd_escaner = ventana_escaner.winfo_id()
            try:
                win32gui.ShowWindow(hwnd_escaner, win32con.SW_RESTORE)
                win32gui.SetForegroundWindow(hwnd_escaner)
                win32gui.BringWindowToTop(hwnd_escaner)
            except Exception:
                pass
        
        # Cerrar letrero
        temp_root.after(3100, lambda: [letrero_instance.cerrar_letrero(), temp_root.destroy()])
        return True
    else:
        # Cerrar letrero si hay error
        if letrero_instance:
            letrero_instance.cerrar_letrero()
        temp_root.destroy()
        messagebox.showerror("Error", "No se encontró la ventana de NiceLabel abierta")
        return False
# ---------- CLASE HISTORIAL MANAGER ----------
class HistorialManager:
    def __init__(self, root):
        self.root = root
        
    def mostrar_historial(self):
        historial_window = tk.Toplevel(self.root)
        historial_window.title("Historial de Códigos Escaneados")
        historial_window.geometry("600x400")
        historial_window.attributes("-topmost", True)
        
        
        frame = ttk.Frame(historial_window)
        frame.pack(fill="both", expand=True, padx=10, pady=10)
        
        tree = ttk.Treeview(frame, columns=("Código", "Fecha"), show="headings")
        tree.heading("Código", text="Código")
        tree.heading("Fecha", text="Fecha y Hora")
        
        scrollbar = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=scrollbar.set)
        
        tree.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        
        try:
            archivo_path = recurso_absoluto(ARCHIVO_CODIGOS)
            if os.path.exists(archivo_path):
                with open(archivo_path, "r", encoding="utf-8") as f:
                    lector = csv.reader(f)
                    for fila in lector:
                        if fila:
                            tree.insert("", "end", values=(fila[0], fila[1] if len(fila) > 1 else ""))
        except Exception:
            pass

# ---------- VENTANA BLANCA FIJA ----------
class VentanaBlanca:
    def __init__(self, parent):
        self.parent = parent
        self.total_meta = 0
        self.actual_contador = 0
        self.crear_ventana_blanca()
        
    def crear_ventana_blanca(self):
        self.ventana = tk.Toplevel(self.parent)
        self.ventana.geometry("780x199+0+220") #VENTANA BLANCA 
        self.ventana.configure(bg='white')
        self.ventana.resizable(False, False)
        self.ventana.overrideredirect(True)
        self.ventana.attributes("-topmost", True)
        self.ventana.protocol("WM_DELETE_WINDOW", lambda: None)
        
        main_frame = tk.Frame(self.ventana, bg='white')
        main_frame.pack(fill="both", expand=True, padx=20, pady=20)
        
        # Contador principal - FALTANTES
        # Frame contenedor de ambos contadores
        self.frame_contadores = tk.Frame(main_frame, bg='white')
        self.frame_contadores.pack(fill="x", pady=(0, 15))

        # Configurar columnas para que tengan el mismo ancho
        self.frame_contadores.grid_columnconfigure(0, weight=1)
        self.frame_contadores.grid_columnconfigure(1, weight=1)
        self.frame_contadores.grid_rowconfigure(0, weight=1)

        # 🟢 Panel izquierdo - TOTAL (verde)
        self.frame_total = tk.Frame(self.frame_contadores, bg='#2e7d32', bd=2, relief=tk.RIDGE)
        self.frame_total.grid(row=0, column=0, sticky="nsew", padx=(10, 5), pady=5)

        self.label_total = tk.Label(
            self.frame_total,
            text="TOTAL CODIGOS A ESCANEAR:",
            font=("Segoe UI", 16, "bold"),
            bg='#2e7d32', fg='white'
        )
        self.label_total.pack(pady=(20,5))

        self.contador_total = tk.Label(
            self.frame_total,
            text="0",
            font=("Segoe UI", 40, "bold"),
            bg='#2e7d32', fg='white'
        )
        self.contador_total.pack(pady=(5,20))

        # 🔴 Panel derecho - FALTANTES con fondo blanco y letras rojas
        self.frame_faltantes = tk.Frame(self.frame_contadores, bg='white', bd=2, relief=tk.RIDGE)
        self.frame_faltantes.grid(row=0, column=1, sticky="nsew", padx=(5,10), pady=5)

        self.label_faltantes = tk.Label(
            self.frame_faltantes, 
            text="FALTAN CODIGOS POR ESCANEAR:",
            font=("Segoe UI", 16, "bold"),
            bg='white', fg='#d32f2f'
        )
        self.label_faltantes.pack(pady=(20,5))

        self.contador_faltantes = tk.Label(
            self.frame_faltantes,
            text="0",
            font=("Segoe UI", 40, "bold"),
            bg='white', fg='#d32f2f'
        )
        self.contador_faltantes.pack(pady=(5,20))

        # Mostrar la ventana
        self.ventana.deiconify()
        self.ventana.lift()
    
    def actualizar_contador(self, total_meta, actual_escaneados):
        """Actualiza el contador con el total y los escaneados actuales"""
        self.total_meta = total_meta
        self.actual_contador = actual_escaneados
        faltantes = total_meta - actual_escaneados

        # Asegurar que los faltantes no sean negativos
        if faltantes < 0:
            faltantes = 0

        # Actualizar contador de faltantes
        self.contador_faltantes.config(text=str(faltantes))

        # ✅ Mostrar el total como número grande en el panel verde
        self.contador_total.config(text=str(total_meta))

        # Mantener el título fijo
        self.label_total.config(text="TOTAL CODIGOS A ESCANEAR:")

        # Cambiar color según el progreso
        if faltantes == 0:
            self.contador_faltantes.config(fg='#d32f2f')  # Verde cuando está completo
            self.label_faltantes.config(text="TOTAL CODIGOS POR ESCANEAR:", fg='#d32f2f')
        elif faltantes > 0:
            self.contador_faltantes.config(fg='#d32f2f')  # Rojo cuando faltan
            self.label_faltantes.config(text="FALTAN CODIGOS POR ESCANEAR:", fg='#d32f2f')
        else:
            self.contador_faltantes.config(fg='#FF9800')  # Naranja para casos especiales
            self.label_faltantes.config(text="ESTADO INCONSISTENTE", fg='#FF9800')
        
        print(f"📊 Contador actualizado: Meta={total_meta}, Escaneados={actual_escaneados}, Faltantes={faltantes}")

# ---------- VENTANA BLANCA 2 (INFORMACIÓN ADICIONAL) ----------
class VentanaBlanca2:
    def __init__(self, parent):
        self.parent = parent
        self.crear_ventana_blanca2()
        
    def mantener_arriba_sin_foco(self):
        if self.ventana.winfo_exists():
            # Levanta la ventana sin forzar foco
            self.ventana.lift()
            self.ventana.attributes("-topmost", True)
            # Repite cada 500 ms (más suave para CPU)
            self.ventana.after(500, self.mantener_arriba_sin_foco)

    def crear_ventana_blanca2(self):
        self.ventana = tk.Toplevel(self.parent)
        self.ventana.geometry("1920x80+0+1020")
        self.ventana.configure(bg='white')
        self.ventana.resizable(False, False)
        self.ventana.overrideredirect(True)
        self.ventana.protocol("WM_DELETE_WINDOW", lambda: None)

        main_frame = tk.Frame(self.ventana, bg='white')
        main_frame.pack(fill="both", expand=True, padx=30, pady=30)

        info_frame = tk.Frame(main_frame, bg='white')
        info_frame.pack(fill="both", expand=True)
#        # AGREGAR EL FOOTER AQUÍ
        label_footer = tk.Label(
            main_frame, 
            text="© 2025 Luis Enrique Santiago Pérez. Todos los derechos reservados.", 
            font=("Arial", 10, "bold"), 
            fg="gray",
            bg='white'
        )
        label_footer.pack(side="bottom", pady=0)

        self.actualizar_informacion()

        self.ventana.deiconify()
        self.ventana.lift()
        self.ventana.attributes("-topmost", True)
        self.mantener_arriba_sin_foco()  # Mantiene la ventana encima sin robar foco
        
    def actualizar_informacion(self):
        """Actualiza la información mostrada en la ventana"""
        try:
            # Programar próxima actualización
            self.ventana.after(5000, self.actualizar_informacion)
            
        except Exception:
            pass
    
    def mostrar(self):
        if self.ventana.winfo_exists():
            self.ventana.deiconify()
            self.ventana.lift()
    
    def ocultar(self):
        if self.ventana.winfo_exists():
            self.ventana.withdraw()


# ---------- VENTANA TRANSPARENTE QUE SÍ PASA CLICS ----------
class VentanaTransparente:
    def __init__(self, parent):
        self.parent = parent
        self.crear_ventana_transparente()
        
    def crear_ventana_transparente(self):
        self.ventana = tk.Toplevel(self.parent)
        self.ventana.geometry("1180x860+760+234")
        self.ventana.configure(bg='black')  # Color que usaremos como transparente
        self.ventana.overrideredirect(True)
        self.ventana.attributes("-topmost", True)
        self.ventana.attributes("-alpha", 0.2)  # Casi invisible
        self.ventana.protocol("WM_DELETE_WINDOW", lambda: None)
        
        # Configurar ventana para pasar clics
        self.configurar_click_through()
        
        self.ventana.deiconify()
        
    def configurar_click_through(self):
        """Configura la ventana para que pase los clics a través"""
        try:
            import ctypes
            from ctypes import wintypes
            
            # Obtener el handle de la ventana
            hwnd = ctypes.windll.user32.GetParent(self.ventana.winfo_id())
            
            # Constantes de Windows API
            GWL_EXSTYLE = -20
            WS_EX_LAYERED = 0x00080000
            WS_EX_TRANSPARENT = 0x00000020
            
            # Obtener estilo actual
            ex_style = ctypes.windll.user32.GetWindowLongW(hwnd, GWL_EXSTYLE)
            
            # Agregar los estilos necesarios
            nuevo_style = ex_style | WS_EX_LAYERED | WS_EX_TRANSPARENT
            
            # Aplicar nuevos estilos
            ctypes.windll.user32.SetWindowLongW(hwnd, GWL_EXSTYLE, nuevo_style)
            
            # Forzar redibujado
            ctypes.windll.user32.SetWindowPos(hwnd, 0, 0, 0, 0, 0, 0x0020)
            
            print("✅ Ventana configurada correctamente para pasar clics")
            
        except Exception as e:
            print(f"❌ Error configurando click-through: {e}")
            # Fallback: hacerla completamente transparente
            self.ventana.attributes("-alpha", 0.0)
    
    def mostrar(self):
        if self.ventana.winfo_exists():
            self.ventana.deiconify()
            self.ventana.lift()
    
    def ocultar(self):
        if self.ventana.winfo_exists():
            self.ventana.withdraw()
#----------------------------
class VentanaPequena:
    def __init__(self, parent):
        self.parent = parent
        self.visible = False
        self.crear_ventana_pequena()
        
        # ✅ MOSTRAR AUTOMÁTICAMENTE AL CREARSE
        self.mostrar_inmediato()
        
    def crear_ventana_pequena(self):
        """Crea una ventana blanca pequeña dentro del área de la ventana transparente"""
        self.ventana = tk.Toplevel(self.parent)
        
        # Posicionar dentro de la ventana transparente (1150x800+782+234)
        # Centrada en la ventana transparente
        ancho = 1000
        alto = 100
        x = 150 + (260 - ancho) // 2
        y = 234 + (1600 - alto) // 2
        
        self.ventana.geometry(f"{ancho}x{alto}+{x}+{y}")
        self.ventana.configure(bg='white')
        self.ventana.overrideredirect(True)
        self.ventana.attributes("-topmost", True)
        self.ventana.protocol("WM_DELETE_WINDOW", lambda: None)
        
        # Frame principal
        main_frame = tk.Frame(self.ventana, bg='white', padx=10, pady=10)
        main_frame.pack(fill="both", expand=True)
        
        # Mensaje en la ventana pequeña
        self.mensaje = tk.Label(
            main_frame,
            text="🖱️ ESCANEA EN MOUSE",
            font=("Segoe UI", 14, "bold"),
            bg='white',
            fg='#2c3e50'
        )
        self.mensaje.pack(expand=True)
        
        print("✅ Ventana pequeña creada")
    
    def mostrar_inmediato(self):
        """Muestra la ventana pequeña inmediatamente al crearse"""
        if self.ventana.winfo_exists() and not self.visible:
            self.ventana.deiconify()
            self.ventana.lift()
            self.visible = True
            print("👁️ Ventana pequeña MOSTRADA (inmediato)")
    
    def mostrar(self):
        """Muestra la ventana pequeña"""
        if self.ventana.winfo_exists() and not self.visible:
            self.ventana.deiconify()
            self.ventana.lift()
            self.visible = True
            print("👁️ Ventana pequeña MOSTRADA")
    
    def ocultar(self):
        """Oculta la ventana pequeña"""
        if self.ventana.winfo_exists() and self.visible:
            self.ventana.withdraw()
            self.visible = False
            print("👁️ Ventana pequeña OCULTADA")
             

# ---------- CLASE APP BLOQUEO PRINCIPAL ----------
class AppBloqueo:
    def __init__(self, root, cantidad=5, control_visibilidad=None):
        self.root = root
        self.historial = HistorialManager(self.root)
        self.codigos = []
        
        # ✅ RESETEAR META A 0 AL INICIAR SI NO HAY SESIÓN
        self.meta = 0  # Empezar con meta en 0
        self.parte_fija = None
        self.codigos_guardados = cargar_codigos_guardados()
        self.control_visibilidad = control_visibilidad
        self.sesion_cargada = False
        
        # NUEVAS VARIABLES PARA PARPADEO DE BORDES EN ESCANEO
        self.parpadeo_escanero_activo = False
        self.parpadeando_escanero = False
        self.colores_borde_escanero = ['#2196F3', '#2196F3']  # Verde, Naranja
        self.grosor_borde_escanero = [4, 8]  # Grosor variable
        
        # AGREGAR LETRERO TEMPORAL
        self.letrero_temporal = LetreroTemporal(self.root)

        try:
            meta_path = recurso_absoluto("meta_value.txt")
            if os.path.exists(meta_path):
                os.remove(meta_path)
                print("🗑️ Archivo meta_value.txt eliminado para empezar en 0")
        except:
            pass
        
        # INICIALIZAR CONTADOR EN 0 AL INICIAR
        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_blanca'):
            self.control_visibilidad.ventana_blanca.actualizar_contador(0, 0)

        self.root.title("Escáner de Códigos")
        self.root.geometry("1922x235+0+0")  
        self.root.configure(bg="#f5f5f5")
        self.root.attributes("-topmost", True)
        self.root.overrideredirect(True)
        self.root.protocol("WM_DELETE_WINDOW", self.intentar_cerrar)

        style = ttk.Style()
        style.configure("TButton", font=("Segoe UI", 11), padding=6)
        style.configure("TEntry", font=("Segoe UI", 12))
        style.configure("TLabel", font=("Segoe UI", 12), background="#f5f5f5")
        style.configure("Danger.TButton", background="#d9534f", foreground="black")

        main_frame = tk.Frame(self.root, bg="#f5f5f5", padx=20, pady=10)
        main_frame.pack(expand=True, fill="both")

        self.bloque_frame = tk.Frame(main_frame, bg="#ffffff", width=400, relief=tk.RIDGE, bd=2)
        self.bloque_frame.pack(side="left", fill="y", padx=(0, 20), pady=5)

        # REEMPLAZAR TEXTO DE BLOQUEO CON LOGO Y BOTÓN X
        try:
            img = Image.open(recurso_absoluto("logo.png"))
            img = img.resize((200, 80), Image.Resampling.LANCZOS)
            self.logo_img = ImageTk.PhotoImage(img)
            lbl_logo = tk.Label(self.bloque_frame, image=self.logo_img, bg="white")
            lbl_logo.pack(pady=(15, 10))
            
            # BOTÓN X PARA CERRAR (NUEVO)
            btn_cerrar_programa = ttk.Button(
                self.bloque_frame, 
                text="❌ Cerrar Programa", 
                command=self.intentar_cerrar,
                style="Danger.TButton"
            )
            btn_cerrar_programa.pack(pady=(0, 5))
            
        except Exception:
            btn_cerrar_programa = ttk.Button(
                self.bloque_frame, 
                text="❌ Cerrar Programa", 
                command=self.intentar_cerrar,
                style="Danger.TButton"
            )
            btn_cerrar_programa.pack(pady=(20, 5))

        self.escaner_frame = tk.Frame(main_frame, bg="#f5f5f5")
        self.escaner_frame.pack(side="left", expand=True, fill="both", padx=15, pady=5)

        # LETRERO DE PARTE FIJA
        self.frame_parte_fija = tk.Frame(
            self.escaner_frame,
            bg="#e8f4fd",
            relief=tk.RIDGE,
            bd=2,
            height=60
        )
        self.frame_parte_fija.pack(fill="x", pady=(0, 5))
        self.frame_parte_fija.pack_propagate(False)

        # Configurar rejilla DENTRO del frame de parte fija
        self.frame_parte_fija.grid_rowconfigure(0, weight=0)
        self.frame_parte_fija.grid_rowconfigure(1, weight=1)
        self.frame_parte_fija.grid_columnconfigure(0, weight=1)

        # Letrero en esquina superior izquierda
        self.label_instruccion = ttk.Label(
            self.frame_parte_fija,
            text="🔍 Esperando Número de Parte...",
            font=("Segoe UI", 10, "bold"),
            background="#e8f4fd",
            anchor="w"
        )
        self.label_instruccion.grid(row=0, column=0, sticky="nw", padx=10, pady=(2, 0))

        # Letrero principal
        self.label_parte_fija = ttk.Label(
            self.frame_parte_fija,
            text="NINGUNO",
            font=("Consolas", 68, "bold"),
            foreground="red",
            background="#e8f4fd",
            anchor="center"
        )
        self.label_parte_fija.grid(row=0, column=0, sticky="nsew", padx=500, pady=(0, 0))

        # FRAME SUPERIOR PARA LETRERO GRANDE Y BOTONES
        top_section_frame = tk.Frame(self.escaner_frame, bg="#f5f5f5", height=50)
        top_section_frame.pack(fill="x", pady=(0, 0))
        top_section_frame.pack_propagate(False)

        # LETRERO "ZONA DE ESCANEO DE CÓDIGOS" - MÁS GRANDE Y CENTRAL
        letrero_frame = tk.Frame(top_section_frame, bg="#fff3cd")
        letrero_frame.pack(side="left", fill="both", expand=True, padx=(1, 1), pady=1)

        # Icono de manita que apunta hacia abajo - INICIALMENTE OCULTO
        self.icono_manita_escanero = tk.Label(
            letrero_frame,
            text="",  # INICIALMENTE VACÍO
            font=("Segoe UI", 24),
            bg="#fff3cd",
            fg="#000000"
        )
        self.icono_manita_escanero.pack(side="left", padx=(10, 5))

        letrero_zona = tk.Label(
            letrero_frame,
            text="⚠️ ZONA DE ESCANEO DE CÓDIGOS A CONTAR ⚠️",
            font=("Segoe UI", 20, "bold"),
            bg="#fff3cd",
            fg="#856404",
            relief=tk.RIDGE,
            bd=1,
            padx=1,
            pady=1
        )
        letrero_zona.pack(side="left", fill="both", expand=True)

        # Botones (lado derecho) - ELIMINAR BOTÓN CARGAR SESIÓN
        botones_derecha = tk.Frame(top_section_frame, bg="#f5f5f5")
        botones_derecha.pack(side="right")

        # Botones con texto normal (SIN BOTÓN CARGAR SESIÓN)
        btn_historial = ttk.Button(botones_derecha, text="📚 Historial", command=self.historial.mostrar_historial, style="Warning.TButton")
        btn_historial.pack(side="left", padx=(0, 5))

        btn_buscar = ttk.Button(botones_derecha, text="🔍 Buscar/Eliminar", command=self.mostrar_buscador, style="Warning.TButton")
        btn_buscar.pack(side="left", padx=(0, 5))

        btn_resetear = ttk.Button(botones_derecha, text="🔄 Restablecer", command=self.solicitar_resetear_sesion, style="Warning.TButton")
        btn_resetear.pack(side="left", padx=(0, 5))

        # Campo de entrada de códigos - CON BORDE PARPADEANTE
        self.entry = tk.Entry(
            self.escaner_frame, 
            font=("Segoe UI", 15),
            relief="flat",
            highlightbackground='SystemButtonFace',
            highlightcolor='SystemButtonFace',
            highlightthickness=1,
            bg='white',
            fg='black'
        )
        self.entry.pack(fill="x", pady=(0, 0), ipady=8)
        self.entry.focus()
        self.entry.bind("<Return>", self.agregar_codigo)

        # Lista de códigos escaneados
        self.lista = tk.Listbox(self.escaner_frame, height=4, font=("Segoe UI", 10))
        self.lista.pack(fill="both", expand=True, pady=(0, 5))

        style.configure("Warning.TButton", background="#f0ad4e", foreground="black")
        style.configure("Danger.TButton", background="#d9534f", foreground="black")
        
        threading.Thread(target=self.observar_cambios_meta, daemon=True).start()
        threading.Thread(target=self.observar_estado_bloqueo, daemon=True).start()
        # ✅ NUEVO: INICIAR ACTUALIZACIÓN PERIÓDICA DEL CACHE
        self.iniciar_actualizacion_cache()
        # Verificar si hay sesión disponible al iniciar
        self.root.after(1500, self.verificar_sesion_disponible)
        # ✅ AGREGAR ESTA LÍNEA - Ejecutar movimiento de mouse al iniciar
        self.root.after(1000, self.ejecutar_mouse_inicio)
        # INICIAR PARPADEO CUANDO SE ESTABLECE LA PARTE FIJA
        self.root.after(2000, self.verificar_inicio_parpadeo)

 #FUNCION DE MANITA       
    def mostrar_manita_escanero(self):
                """Muestra la manita en el letrero de escaneo"""
                try:
                    if hasattr(self, 'icono_manita_escanero'):
                        self.icono_manita_escanero.config(text="👇")
                        print("🖐️ Mostrando manita en zona de escaneo")
                except Exception as e:
                    print(f"❌ Error mostrando manita escaneo: {e}")

    def ocultar_manita_escanero(self):
            """Oculta la manita en el letrero de escaneo"""
            try:
                if hasattr(self, 'icono_manita_escanero'):
                    self.icono_manita_escanero.config(text="")
                    print("🖐️ Ocultando manita en zona de escaneo")
            except Exception as e:
                print(f"❌ Error ocultando manita escaneo: {e}")




    # --- NUEVOS MÉTODOS PARA PARPADEO DE BORDES EN ESCANEO ---

    def iniciar_parpadeo_escanero(self):
            """Inicia el efecto de parpadeo para el borde de ESCANEO"""
            if not self.parpadeo_escanero_activo:
                self.parpadeo_escanero_activo = True
                self.parpadeando_escanero = True
                self.ejecutar_parpadeo_escanero()
                # MOSTRAR MANITA AL INICIAR PARPADEO
                self.mostrar_manita_escanero()
                print("🎯 INICIANDO PARPADEO DE BORDE EN ESCANEO")

    def detener_parpadeo_escanero(self):
        """Detiene el efecto de parpadeo para el borde de ESCANEO"""
        self.parpadeo_escanero_activo = False
        self.parpadeando_escanero = False
        # Restaurar borde normal
        try:
            self.entry.config(
                highlightbackground='SystemButtonFace', 
                highlightcolor='SystemButtonFace',
                highlightthickness=1
            )
            # OCULTAR MANITA AL DETENER PARPADEO
            self.ocultar_manita_escanero()
            print("⏹️ DETENIENDO PARPADEO DE BORDE EN ESCANEO")
        except:
            pass

    def ejecutar_parpadeo_escanero(self):
        """Ejecuta el efecto de parpadeo para el borde de ESCANEO"""
        if not self.parpadeo_escanero_activo or not self.entry.winfo_exists():
            return

        if self.parpadeando_escanero:
            # Estado 1 - borde verde grueso
            color = self.colores_borde_escanero[0]  # Verde
            grosor = self.grosor_borde_escanero[1]  # 8px (grueso)
        else:
            # Estado 2 - borde naranja menos grueso
            color = self.colores_borde_escanero[1]  # Naranja
            grosor = self.grosor_borde_escanero[0]  # 4px (menos grueso)
        
        # Aplicar borde con efecto de parpadeo
        self.entry.config(
            highlightbackground=color,
            highlightcolor=color,
            highlightthickness=grosor
        )
        
        self.parpadeando_escanero = not self.parpadeando_escanero
        # Parpadeo más rápido (500ms = medio segundo)
        self.root.after(500, self.ejecutar_parpadeo_escanero)

    # ✅ MÉTODO NUEVO 1: Iniciar actualización periódica
    def iniciar_actualizacion_cache(self):
        """Inicia la actualización periódica del cache para otras funciones"""
        # Primera actualización después de 1 minuto
        self.root.after(60000, self.actualizar_cache_periodicamente)  # 1 minuto
        print("🔄 Sistema de actualización de cache iniciado")
    
    # ✅ MÉTODO NUEVO 2: Actualización periódica
    def actualizar_cache_periodicamente(self):
        """Actualiza cache cada 15 minutos para otras funcionalidades"""
        try:
            self.codigos_guardados = cargar_codigos_guardados()
            print(f"🔄 Cache histórico actualizado: {len(self.codigos_guardados)} códigos")
        except Exception as e:
            print(f"❌ Error actualizando cache: {e}")
        
        # Programar próxima actualización (15 minutos)
        if hasattr(self, 'root') and self.root.winfo_exists():
            self.root.after(900000, self.actualizar_cache_periodicamente)  # 15 min
    
    # ✅ MÉTODO NUEVO 3: Verificación directa en archivo CSV
    def verificar_en_archivo_csv(self, codigo_normalizado):
        """Verifica duplicados leyendo directamente del archivo CSV"""
        try:
            archivo_path = recurso_absoluto(ARCHIVO_CODIGOS)
            if not os.path.exists(archivo_path):
                return False
                
            with open(archivo_path, "r", encoding="utf-8") as f:
                lector = csv.reader(f)
                for fila in lector:
                    if fila and fila[0].strip():
                        codigo_archivo_normalizado = self.normalizar_codigo(fila[0])
                        if codigo_archivo_normalizado == codigo_normalizado:
                            return True
            return False
        except Exception as e:
            print(f"❌ Error leyendo archivo CSV: {e}")
            return False
    
    def ejecutar_mouse_inicio(self):
        """Ejecuta el movimiento del mouse al iniciar el programa"""
        print("🖱️ Ejecutando movimiento de mouse al inicio...")
        # Mostrar letrero durante la operación
        self.letrero_temporal.mostrar_letrero("🖱️ INICIALIZANDO POSICIÓN DE MOUSE...", 1500)
        mover_mouse_y_doble_clic()

    def mostrar_ventana_pequena_despues_reset(self):
        """Muestra la ventana pequeña después de resetear"""
        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_pequena'):
            self.control_visibilidad.ventana_pequena.mostrar()

    def guardar_sesion_actual(self):
        """Guarda la sesión actual llamando a la función externa"""
        try:
            success = guardar_sesion_actual(self.codigos, self.parte_fija, self.meta)
            if success:
                print(f"💾 Sesión guardada: {len(self.codigos)} códigos, parte: {self.parte_fija}")
            else:
                print("❌ Error al guardar sesión")
        except Exception as e:
            print(f"❌ Error en guardar_sesion_actual: {e}")

    def verificar_sesion_disponible(self):
        """Verifica si hay una sesión guardada disponible al iniciar el programa"""
        print("🔍 EJECUTANDO VERIFICACIÓN DE SESIÓN AL INICIAR...")
        
        # Diagnóstico adicional
        verificar_contenido_sesion_db()
        
        codigos, parte_fija, meta = cargar_sesion_guardada()
        
        print(f"🔍 RESULTADO CARGA SESIÓN: {len(codigos) if codigos else 0} códigos, parte: {parte_fija}, meta: {meta}")
        
        if codigos and len(codigos) > 0:
            # ✅ OCULTAR VENTANA PEQUEÑA MIENTRAS SE PREGUNTA AL USUARIO
            self.ocultar_ventana_pequena()
            
            respuesta = messagebox.askyesno(
                "📂 SESIÓN GUARDADA DISPONIBLE", 
                f"Se encontró una sesión guardada con:\n\n"
                f"• {len(codigos)} códigos escaneados\n"
                f"• Parte fija: {parte_fija if parte_fija else 'No detectada'}\n"
                f"• Meta: {meta}\n\n"
                "¿Deseas cargar esta sesión ahora?\n\n"
                "⚠️ Atención: Si oprime NO, la sesión será eliminada permanentemente ⚠️"
            )
            
            if respuesta:
                self.cargar_sesion_en_programa(codigos, parte_fija, meta)
            else:
                print("🔍 Usuario decidió NO cargar la sesión existente")
                # Si no se carga, eliminar la sesión guardada
                eliminar_sesion_guardada()
                # ✅ ASEGURAR QUE LA ETIQUETA ESTÉ EN ESTADO INICIAL
                if hasattr(self, 'mouse_app') and self.mouse_app:
                    self.mouse_app.resetear_etiqueta_principal()
                # ✅ MOSTRAR VENTANA PEQUEÑA SI EL USUARIO DECIDIÓ NO CARGAR
                self.mostrar_ventana_pequena()
        else:
            print("🔍 No se encontró sesión para cargar al iniciar")

    def normalizar_codigo(self, codigo):
        """
        Normaliza código para comparación consistente
        - Convierte a mayúsculas
        - Elimina TODOS los espacios
        - Elimina TODOS los caracteres especiales (guiones, puntos, etc.)
        - Mantiene solo letras y números
        """
        if not codigo:
            return ""
        
        # Convertir a mayúsculas y eliminar espacios
        codigo_normalizado = str(codigo).upper().replace(" ", "")
        
        # Eliminar TODOS los caracteres no alfanuméricos
        codigo_normalizado = re.sub(r'[^A-Z0-9]', '', codigo_normalizado)
        
        print(f"🔧 NORMALIZACIÓN: '{codigo}' -> '{codigo_normalizado}'")
        return codigo_normalizado

    def cargar_sesion_en_programa(self, codigos, parte_fija, meta):
        """Carga la sesión en el programa con el proceso secuencial correcto"""
        print("🔄 INICIANDO CARGA SECUENCIAL DE SESIÓN...")
        
        # ✅ OCULTAR VENTANA PEQUEÑA AL COMENZAR A CARGAR SESIÓN
        self.ocultar_ventana_pequena()
        self.root.after(2000, self.verificar_inicio_parpadeo)
        # PASO 1: PRIMERO PROCESAR LA PARTE FIJA EN MOUSE
        if parte_fija and hasattr(self, 'mouse_app'):
            print(f"📤 PASO 1: Enviando parte fija a MOUSE: {parte_fija}")
            
            # DETENER PARPADEO DE MOUSE ANTES DE PROCESAR
            self.mouse_app.detener_parpadeo_mouse()
            
            # Procesar la parte fija en MOUSE
            resultado_mouse = self.mouse_app.procesar_parte_fija_cargada(parte_fija)
            
            if not resultado_mouse:
                # ✅ MOSTRAR VENTANA PEQUEÑA SI HUBO ERROR
                self.mostrar_ventana_pequena()
                # REINICIAR PARPADEO DE MOUSE SI HUBO ERROR
                self.mouse_app.iniciar_parpadeo_mouse()
                messagebox.showerror("Error", 
                                f"No se pudo cargar la etiqueta para la parte fija:\n\n"
                                f"📋 {parte_fija}\n\n"
                                f"Verifique que la parte exista en la base de datos.")
                return
            else:
                # ✅ PARTE FIJA PROCESADA EXITOSAMENTE - CAMBIAR ICONO A 👍
                print("✅ Parte fija procesada exitosamente - Cambiando icono a 'bien hecho'")
                # El método procesar_parte_fija_cargada ya debería haber llamado a establecer_parte_cargada
        
        # PASO 2: LIMPIAR SESIÓN ANTERIOR Y CARGAR NUEVA
        print(f"📥 PASO 2: Cargando {len(codigos)} códigos en la sesión")
        
        # Limpiar sesión actual completamente
        self.codigos.clear()
        self.lista.delete(0, tk.END)
        
        # Cargar nueva sesión
        self.codigos = codigos.copy()
        self.parte_fija = parte_fija
        self.meta = meta
        self.sesion_cargada = True

        # Actualizar interfaz
        for i, codigo in enumerate(self.codigos, 1):
            self.lista.insert(tk.END, f"{i}. {codigo}")
        
        # Actualizar letrero de parte fija
        if self.parte_fija:
            self.label_instruccion.config(text="✅ Número de parte detectado - Escanea los códigos que contengan:")
            self.label_parte_fija.config(text=self.parte_fija, foreground="green")
        else:
            self.label_instruccion.config(text="🔍 Esperando Número de Parte...")
            self.label_parte_fija.config(text="NINGUNO", foreground="red")
        
        # PASO 3: ELIMINAR SESIÓN GUARDADA (PERO NO LOS CÓDIGOS DEL HISTORIAL)
        print("🗑️ PASO 3: Eliminando sesión guardada...")
        
        # Eliminar sesión guardada de la base de datos
        eliminar_sesion_guardada()
        
        # Actualizar contador
        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_blanca'):
            self.control_visibilidad.ventana_blanca.actualizar_contador(self.meta, len(self.codigos))
        
        # ✅ VERIFICAR SI EL ICONO SE CAMBIÓ CORRECTAMENTE
        if parte_fija and hasattr(self, 'mouse_app'):
            # Verificar si el icono está en estado "bien hecho"
            if (hasattr(self.mouse_app, 'label_icono') and 
                self.mouse_app.label_icono.cget('text') != "👍"):
                print("⚠️ Icono no cambió correctamente, forzando cambio...")
                self.mouse_app.establecer_parte_cargada()
        
        # ✅ MANEJO DE PARPADEO SEGÚN ESTADO DE LA SESIÓN
        if len(self.codigos) >= self.meta:
            self.entry.config(state=tk.DISABLED)
            # SI YA ESTÁ COMPLETA, DETENER PARPADEO DE ESCANEO Y REINICIAR MOUSE
            self.detener_parpadeo_escanero()
            self.mouse_app.iniciar_parpadeo_mouse()
            # Mostrar ventana pequeña inmediatamente
            self.mostrar_ventana_pequena()
            messagebox.showinfo("Sesión Cargada", 
                            f"Sesión cargada exitosamente.\n"
                            f"Ya se alcanzó la meta de {self.meta} códigos.\n"
                            f"Presiona 'Restablecimiento de sesión' si deseas empezar de nuevo.")
        else:
            self.entry.config(state=tk.NORMAL)
            # SI NO ESTÁ COMPLETA, ESCANEO DEBE SEGUIR PARPADEANDO
            # (ya se inició en el paso 1 si la parte fija se procesó exitosamente)
            print("✅ Sesión cargada - Escaneo listo para continuar")
        
        print("✅ CARGA SECUENCIAL COMPLETADA")

    def establecer_parte_fija_desde_mouse(self, parte_fija):
        """Establece la parte fija detectada por MOUSE y la muestra en el letrero"""
        if len(parte_fija) > 12:
            parte_fija = parte_fija[:12]
        
        self.parte_fija = parte_fija
        
        print(f"✅ PARTE FIJA ESTABLECIDA: {parte_fija}")
        
        self.label_instruccion.config(text="✅ Número de parte detectado - Escanea los códigos que contengan:")
        self.label_parte_fija.config(text=parte_fija, foreground="green")
        
        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_blanca'):
            self.control_visibilidad.ventana_blanca.actualizar_contador(self.meta, len(self.codigos))

        # INICIAR PARPADEO EN ESCANEO CUANDO SE ESTABLECE LA PARTE FIJA
        self.iniciar_parpadeo_escanero()
        
        # Guardar sesión actual
        self.guardar_sesion_actual()

    def validar_contra_parte_fija(self, codigo_normalizado):
        """Valida que el código normalizado contenga la parte fija establecida"""
        if not self.parte_fija:
            return False, "No se ha detectado formato desde MOUSE.\n\nPrimero escanee un código en la ventana MOUSE para detectar el formato."
        
        # Normalizar también la parte fija para comparación
        parte_fija_normalizada = self.normalizar_codigo(self.parte_fija)
        
        if parte_fija_normalizada in codigo_normalizado:
            return True, "OK"
        else:
            mensaje = f"""EL CÓDIGO ESCANEADO NO COINCIDE CON EL FORMATO REQUERIDO

📋 FORMATO ESPERADO: {self.parte_fija}
🔧 FORMATO NORMALIZADO: {parte_fija_normalizada}
📥 CÓDIGO RECIBIDO: {codigo_normalizado}

🚫 SOLO SE ACEPTAN CÓDIGOS QUE CONTENGAN: {self.parte_fija}

Por favor, escanee únicamente códigos que correspondan al formato detectado."""
            return False, mensaje

    def solicitar_resetear_sesion(self):
        ventana_pass = tk.Toplevel(self.root)
        ventana_pass.title("Contraseña Requerida")
        ventana_pass.geometry("300x150+600+400")
        ventana_pass.attributes("-topmost", True)
        ventana_pass.resizable(False, False)
        ventana_pass.grab_set()
        
        ttk.Label(ventana_pass, text="Contraseña de administrador:").pack(pady=15)
        
        entry_pass = ttk.Entry(ventana_pass, show="*")
        entry_pass.pack(pady=5, padx=20, fill="x")
        entry_pass.focus()
        
        def verificar():
            if entry_pass.get() == CONTRASENA_CORRECTA:
                ventana_pass.destroy()
                self.resetear_sesion_completo()
            else:
                messagebox.showerror("Error", "Contraseña incorrecta")
                entry_pass.delete(0, tk.END)
                entry_pass.focus()
                
        entry_pass.bind("<Return>", lambda e: verificar())
        ttk.Button(ventana_pass, text="Aceptar", command=verificar).pack(pady=10)

    def resetear_sesion_completo(self):
            print("🔄 INICIANDO RESETEO COMPLETO DE SESIÓN...")
            
            # Mostrar letrero durante el reseteo
            letrero = self.letrero_temporal.mostrar_letrero("🔄 RESTABLECIENDO SESIÓN COMPLETA...", 2000)
            
            if messagebox.askyesno("Confirmar Reset", 
                                "¿Estás seguro de resetear la sesión completa?\n\n"
                                "Se limpiarán todos los códigos de la sesión actual y se reseteará el formato."):
                
                codigos_a_eliminar = self.codigos.copy() if self.codigos else []
                
                self.codigos.clear()
                self.lista.delete(0, tk.END)
                self.entry.config(state=tk.NORMAL)
                self.entry.delete(0, tk.END)
                self.entry.focus()
                self.parte_fija = None
                self.sesion_cargada = False
                self.detener_parpadeo_escanero()
                
                # DETENER PARPADEO EN ESCANEO AL RESETEAR
                self.detener_parpadeo_escanero()
                
                self.label_instruccion.config(text="🔍 Esperando el Número de parte...")
                self.label_parte_fija.config(text="NINGUNO", foreground="red")
                
                # ✅ RESETEAR ETIQUETA EN MOUSE APP
                if hasattr(self, 'mouse_app') and self.mouse_app:
                    self.mouse_app.resetear_etiqueta_principal()
                    # REINICIAR PARPADEO EN MOUSE
                    self.mouse_app.iniciar_parpadeo_mouse()
                
                # RESETEAR CONTADOR A 0
                if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_blanca'):
                    self.control_visibilidad.ventana_blanca.actualizar_contador(0, 0)
                
                # Eliminar archivo de sesión guardada
                eliminar_sesion_guardada()
                
                self.codigos_guardados = cargar_codigos_guardados()
                
                with open(recurso_absoluto("estado_bloqueo.txt"), "w", encoding="utf-8") as f:
                    f.write("MOUSE_ACTIVO")
                
                # ✅ AGREGAR ESTA LÍNEA - Movimiento de mouse al resetear completo
                print("🖱️ Ejecutando movimiento de mouse al resetear completo...")
                mover_mouse_y_doble_clic()
                
                if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'mouse_app'):
                    try:
                        self.control_visibilidad.mouse_app.root_mouse.lift()
                        self.control_visibilidad.mouse_app.root_mouse.focus_force()
                        self.control_visibilidad.mouse_app.entrada_mouse.focus()
                    except Exception:
                        pass
            
            # El letrero se cierra automáticamente
            print("🔄 RESETEO COMPLETO FINALIZADO")

    def mostrar_buscador(self):
        if hasattr(self, 'buscador_codigos'):
            self.buscador_codigos.mostrar_buscador()
    
    def mostrar_control(self):
        if hasattr(self, 'control_visibilidad'):
            self.control_visibilidad.mostrar_control_visibilidad()

    def observar_estado_bloqueo(self):
        ruta_estado = "estado_bloqueo.txt"
        while True:
            try:
                archivo_path = recurso_absoluto(ruta_estado)
                if os.path.exists(archivo_path):
                    with open(archivo_path, "r", encoding="utf-8") as f:
                        estado = f.read().strip()
                    
                    if estado == "MOUSE_ACTIVO":
                        if self.root.winfo_exists():
                            self.root.after(0, self._desactivar_entrada)
                    elif estado == "IMPRESION_ACTIVA":
                        if self.root.winfo_exists():
                            self.root.after(0, self._activar_entrada)
                            
            except Exception:
                pass

            time.sleep(1)

    def _desactivar_entrada(self):
        try:
            self.entry.config(state=tk.DISABLED)
        except Exception:
            pass

    def _activar_entrada(self):
        try:
            self.entry.config(state=tk.NORMAL)
            self.entry.focus()
        except Exception:
            pass

    def observar_cambios_meta(self):
        ruta_meta = "meta_value.txt"
        tiempo_anterior = None

        while True:
            try:
                archivo_path = recurso_absoluto(ruta_meta)
                if os.path.exists(archivo_path):
                    tiempo_mod = os.path.getmtime(archivo_path)
                    if tiempo_anterior is None or tiempo_mod != tiempo_anterior:
                        tiempo_anterior = tiempo_mod

                        with open(archivo_path, "r", encoding="utf-8") as f:
                            contenido = f.read().strip()
                        
                        if contenido:
                            try:
                                nueva_meta = int(float(contenido))
                                if nueva_meta != self.meta:
                                    self.meta = nueva_meta
                                    if self.root.winfo_exists():
                                        self.root.after(0, self._actualizar_label_meta)
                                    if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_blanca'):
                                        self.control_visibilidad.ventana_blanca.actualizar_contador(nueva_meta, len(self.codigos))
                                    self.guardar_sesion_actual()
                            except ValueError:
                                pass
            except Exception:
                pass

            time.sleep(1)

    def _actualizar_label_meta(self):
        pass

    def validar_contrasena(self, event=None):
        if self.entry_pass.get() == CONTRASENA_CORRECTA:
            self.root.destroy()
            os._exit(0)
        else:
            messagebox.showerror("Contraseña incorrecta", "La contraseña ingresada no es válida.")
            self.entry_pass.delete(0, tk.END)
            self.entry_pass.focus()

    def verificar_inicio_parpadeo(self):
        """Verifica si debe iniciar el parpadeo al cargar sesión"""
        if self.parte_fija and len(self.codigos) < self.meta:
            self.iniciar_parpadeo_escanero()
            print("✅ Iniciando parpadeo por sesión cargada")


    def agregar_codigo(self, event=None):
        codigo = self.entry.get().strip()
        
        print(f"🔍 CÓDIGO RECIBIDO: '{codigo}'")
        
        if not codigo:
            return

        # NORMALIZAR CONSISTENTEMENTE
        codigo_normalizado = self.normalizar_codigo(codigo)
        
        print(f"🔍 CÓDIGO NORMALIZADO: '{codigo_normalizado}'")

        if not hasattr(self, 'parte_fija') or not self.parte_fija:
            self.mostrar_mensaje_emergente("ESPERANDO MOUSE", 
                                        "Primero escanea un código en la ventana MOUSE para detectar el formato.")
            self.entry.delete(0, tk.END)
            self.entry.focus()
            return

        es_valido, mensaje = self.validar_contra_parte_fija(codigo_normalizado)
        
        print(f"🔍 RESULTADO VALIDACIÓN: {es_valido}")
        
        if not es_valido:
            self.mostrar_mensaje_emergente("CÓDIGO INVÁLIDO", mensaje)
            self.entry.delete(0, tk.END)
            self.entry.focus()
            return

        # ✅✅✅ NUEVA VERIFICACIÓN MEJORADA:

        # 1. Verificar duplicado en SESIÓN ACTUAL (en tiempo real)
        codigos_sesion_normalizados = [self.normalizar_codigo(c) for c in self.codigos]
        if codigo_normalizado in codigos_sesion_normalizados:
            self.mostrar_mensaje_emergente("CÓDIGO DUPLICADO", 
                                        f"""🔄 ESTE CÓDIGO YA FUE ESCANEADO EN ESTA SESIÓN

    📋 CÓDIGO: {codigo}
    🔧 NORMALIZADO: {codigo_normalizado}

    📊 SESIÓN ACTUAL: {len(self.codigos)}/{self.meta} códigos escaneados

    🚫 No puede escanear el mismo código dos veces en la misma sesión.""")
            self.entry.delete(0, tk.END)
            self.entry.focus()
            return

        # 2. ✅ NUEVO: Verificar duplicado en ARCHIVO CSV (lectura directa)
        if self.verificar_en_archivo_csv(codigo_normalizado):
            self.mostrar_mensaje_emergente("CÓDIGO YA ESCANEADO", 
                                        f"""⚠️ ESTE CÓDIGO YA FUE ESCANEADO PREVIAMENTE

    📋 CÓDIGO: {codigo}
    🔧 NORMALIZADO: {codigo_normalizado}

    🚫 NO SE PUEDE ESCANEAR EL MISMO CÓDIGO MÚLTIPLES VECES""")
            self.entry.delete(0, tk.END)
            self.entry.focus()
            return

        # ✅ SI PASA AMBAS VERIFICACIONES, ES CÓDIGO NUEVO
        # ... (el resto del código se mantiene igual)

        # VERIFICAR DUPLICADO EN SESIÓN ACTUAL
        codigos_normalizados = [self.normalizar_codigo(c) for c in self.codigos]
        
        if codigo_normalizado in codigos_normalizados:
            self.mostrar_mensaje_emergente("CÓDIGO DUPLICADO", 
                                        f"""🔄 ESTE CÓDIGO YA FUE ESCANEADO EN ESTA SESIÓN

📋 CÓDIGO: {codigo}
🔧 NORMALIZADO: {codigo_normalizado}

📊 SESIÓN ACTUAL: {len(self.codigos)}/{self.meta} códigos escaneados

🚫 No puede escanear el mismo código dos veces en la misma sesión.""")
            self.entry.delete(0, tk.END)
            self.entry.focus()
            return

 # AGREGAR CÓDIGO A LA LISTA
        self.codigos.append(codigo)
        self.lista.insert(tk.END, f"{len(self.codigos)}. {codigo}")

        # GUARDAR EN ARCHIVO DE ESCANEOS CONTINUOS
        guardar_escaneo_continuo(codigo, self.parte_fija)
        
        # GUARDAR SESIÓN INMEDIATAMENTE
        self.guardar_sesion_actual()
        
        # ACTUALIZAR CACHE LOCAL
        self.codigos_guardados.add(codigo_normalizado)
        self.entry.delete(0, tk.END)
        self.entry.focus()

        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_blanca'):
            self.control_visibilidad.ventana_blanca.actualizar_contador(self.meta, len(self.codigos))

        if len(self.codigos) >= self.meta:
            self.entry.config(state=tk.DISABLED)
            # DETENER PARPADEO AL COMPLETAR
            self.detener_parpadeo_escanero()
            self.imprimir_automatico()

    def mostrar_mensaje_emergente(self, titulo, mensaje):
        ventana_mensaje = tk.Toplevel(self.root)
        ventana_mensaje.title(titulo)
        ventana_mensaje.geometry("500x300+500+300")
        ventana_mensaje.configure(bg='#ffebee')
        ventana_mensaje.attributes("-topmost", True)
        ventana_mensaje.overrideredirect(False)
        ventana_mensaje.resizable(False, False)
        
        ventana_mensaje.grab_set()
        ventana_mensaje.focus_force()
        
        frame_principal = tk.Frame(ventana_mensaje, bg='#ffebee', padx=20, pady=20)
        frame_principal.pack(fill="both", expand=True)
        
        icono_label = tk.Label(frame_principal, text="⚠️", font=("Arial", 24), 
                            bg='#ffebee', fg='#d32f2f')
        icono_label.pack(pady=(0, 10))
        
        titulo_label = tk.Label(frame_principal, text=titulo, 
                            font=("Segoe UI", 16, "bold"), 
                            bg='#ffebee', fg='#d32f2f')
        titulo_label.pack(pady=(0, 15))
        
        mensaje_label = tk.Label(frame_principal, text=mensaje, 
                                font=("Segoe UI", 12), 
                                bg='#ffebee', fg='#333333',
                                justify="left", wraplength=400)
        mensaje_label.pack(pady=(0, 20))
        
        def cerrar_mensaje():
            ventana_mensaje.destroy()
            self.entry.focus()
        
        btn_ok = tk.Button(frame_principal, text="ENTENDIDO", 
                        command=cerrar_mensaje,
                        font=("Segoe UI", 12, "bold"),
                        bg="#d32f2f", fg="white",
                        padx=30, pady=10,
                        relief="flat")
        btn_ok.pack(pady=10)
        btn_ok.focus()
        
        ventana_mensaje.bind("<Return>", lambda e: cerrar_mensaje())
        ventana_mensaje.lift()
        ventana_mensaje.attributes('-topmost', True)
        
        try:
            import winsound
            winsound.MessageBeep(winsound.MB_ICONEXCLAMATION)
        except:
            pass

    # MODIFICAR ESTE MÉTODO EN LA CLASE AppBloqueo
    def imprimir_automatico(self):
        # Mostrar letrero de preparación de impresión
        letrero = self.letrero_temporal.mostrar_letrero("🖨️ INICIANDO PROCESO DE IMPRESIÓN AUTOMÁTICA...", 0)
        
        def cuenta(seg):
            if seg > 0:
                letrero.mostrar_letrero(f"🖨️ IMPRIMIENDO EN {seg} SEGUNDOS...", 0)
                self.root.after(1000, cuenta, seg - 1)
            else:
                letrero.cerrar_letrero()
                
                # ✅ AHORA SÍ GUARDAR LOS CÓDIGOS EN EL HISTORIAL CSV CUANDO SE COMPLETA LA SESIÓN
                print("💾 GUARDANDO CÓDIGOS EN HISTORIAL CSV (SESIÓN COMPLETADA)")
                guardar_codigos_completos(self.codigos)
                
                # ✅ GENERAR REPORTE PDF ANTES DE IMPRIMIR
                if self.parte_fija:
                    print("📄 GENERANDO REPORTE PDF...")
                    reporte = ReportePDF()
                    
                    # Obtener códigos con fechas para el reporte
                    codigos_con_fechas = []
                    for codigo in self.codigos:
                        codigos_con_fechas.append({
                            'codigo': codigo,
                            'fecha': datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                        })
                    
                    # Generar reporte
                    pdf_path = reporte.generar_reporte_etiqueta(
                        numero_parte=self.parte_fija,
                        codigos_escaneados=codigos_con_fechas,
                        meta_total=self.meta
                    )
                    
                    if pdf_path:
                        print(f"✅ Reporte PDF guardado en: {pdf_path}")
                        
                        # Mostrar mensaje informativo
                        info_letrero = self.letrero_temporal.mostrar_letrero(
                            f"📄 REPORTE GENERADO: {os.path.basename(pdf_path)}", 
                            2000
                        )
                
                if exportar_excel_y_copia():
                    pass
                
                # Ejecutar impresión con su propio letrero
                imprimir_en_nicelabel(ventana_escaner=self.root)
                
                # ✅ AGREGAR ESTA LÍNEA - Movimiento de mouse después de imprimir
                print("🖱️ Ejecutando movimiento de mouse después de imprimir...")
                mover_mouse_y_doble_clic()
                
                self.resetear()
                with open(recurso_absoluto("estado_bloqueo.txt"), "w", encoding="utf-8") as f:
                    f.write("MOUSE_ACTIVO")
                
                self.enfocar_mouse_despues_impresion()

        cuenta(2)

    def enfocar_mouse_despues_impresion(self):
        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'mouse_app'):
            def enfocar():
                try:
                    self.control_visibilidad.mouse_app.root_mouse.lift()
                    self.control_visibilidad.mouse_app.root_mouse.focus_force()
                    self.control_visibilidad.mouse_app.entrada_mouse.focus()
                except Exception:
                    pass
            
            self.root.after(500, enfocar)

    def resetear(self):
            print("🔄 INICIANDO RESETEO AUTOMÁTICO DE SESIÓN...")
            eliminar_sesion_guardada()
            
            self.codigos.clear()
            self.lista.delete(0, tk.END)
            self.entry.config(state=tk.NORMAL)
            self.entry.focus()
            self.parte_fija = None
            self.sesion_cargada = False
            self.detener_parpadeo_escanero()
            
            # ✅ RESETEAR ETIQUETA EN MOUSE APP
            if hasattr(self, 'mouse_app') and self.mouse_app:
                self.mouse_app.resetear_etiqueta_principal()
                # REINICIAR PARPADEO EN MOUSE
                self.mouse_app.iniciar_parpadeo_mouse()
            
            # DETENER PARPADEO EN ESCANEO
            self.detener_parpadeo_escanero()
            
            # RESETEAR CONTADOR A 0
            if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_blanca'):
                self.control_visibilidad.ventana_blanca.actualizar_contador(0, 0)
            
            self.label_instruccion.config(text="🔍 Esperando detección de formato desde MOUSE...")
            self.label_parte_fija.config(text="NINGUNO", foreground="red")
            
            # ✅ AGREGAR MOVIMIENTO DE MOUSE AL RESETEAR
            print("🖱️ Ejecutando movimiento de mouse al resetear...")
            mover_mouse_y_doble_clic()
            
            # ✅ NUEVA LÍNEA: Mostrar ventana pequeña después de resetear
            self.root.after(1500, self.mostrar_ventana_pequena_despues_reset)
            
            print("🔄 RESETEO AUTOMÁTICO FINALIZADO")

    def intentar_cerrar(self):
        def validar():
            if entry.get() == CONTRASENA_CORRECTA:
                # ✅ SIEMPRE GUARDAR LA SESIÓN ACTUAL ANTES DE CERRAR
                if self.codigos:  # Si hay códigos en la sesión actual
                    print(f"💾 Guardando sesión antes de cerrar: {len(self.codigos)} códigos")
                    guardar_sesion_actual(self.codigos, self.parte_fija, self.meta)
                
                # ✅ RESETEAR ETIQUETA EN MOUSE APP ANTES DE CERRAR
                if hasattr(self, 'mouse_app') and self.mouse_app:
                    self.mouse_app.resetear_etiqueta_principal()
                
                ventana_cierre.destroy()
                self.root.destroy()
                os._exit(0)
            else:
                messagebox.showerror("Error", "Contraseña incorrecta")
                entry.delete(0, tk.END)
                entry.focus()

        ventana_cierre = tk.Toplevel(self.root)
        ventana_cierre.title("Cerrar Programa")
        ventana_cierre.geometry("330x150+90+400")
        ventana_cierre.grab_set()
        ventana_cierre.resizable(False, False)
        ventana_cierre.attributes("-topmost", True)

        label = ttk.Label(ventana_cierre, text="Ingresa la contraseña para cerrar la Aplicacion:")
        label.pack(pady=10)

        entry = ttk.Entry(ventana_cierre, show="*")
        entry.pack(padx=20, fill="x")
        entry.focus()
        entry.bind("<Return>", lambda e: validar())

        ttk.Button(ventana_cierre, text="Validar", command=validar).pack(pady=10)

    def ocultar_ventana_pequena(self):
        """Oculta la ventana pequeña"""
        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_pequena'):
            self.control_visibilidad.ventana_pequena.ocultar()
    
    def mostrar_ventana_pequena(self):
        """Muestra la ventana pequeña"""
        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_pequena'):
            self.control_visibilidad.ventana_pequena.mostrar()

# ---------- INICIALIZACIÓN ----------
def establecer_estado_inicial():
    estado_path = recurso_absoluto("estado_bloqueo.txt")
    with open(estado_path, "w", encoding="utf-8") as f:
        f.write("MOUSE_ACTIVO")

if __name__ == "__main__":
    try:
        print("🚀 INICIANDO PROGRAMA...")
        establecer_estado_inicial()
        
        # Verificar y limpiar archivos al inicio
        verificar_y_limpiar_archivos_al_inicio()
        
        # Crear tabla de sesión al inicio
        crear_tabla_sesion_db()
        
        root = tk.Tk()
        root.withdraw()
        
        # Crear letrero temporal global
        global letrero_temporal
        letrero_temporal = LetreroTemporal(root)
        
        control_visibilidad = ControlVisibilidad(root)
        bloqueador_pantalla = BloqueadorPantalla(root)
        
        app_bloqueo = AppBloqueo(root, cantidad=5, control_visibilidad=control_visibilidad)
        mouse_app = MouseApp(root, control_visibilidad=control_visibilidad)
        
        buscador_codigos = BuscadorCodigos(root, app_bloqueo)
        app_bloqueo.buscador_codigos = buscador_codigos
        
        # CREAR TODAS LAS VENTANAS
        # CREAR TODAS LAS VENTANAS (TODAS SE INICIAN JUNTAS)
        print("🔄 Creando ventana blanca...")
        ventana_blanca = VentanaBlanca(root)

        print("🔄 Creando ventana blanca 2...")
        ventana_blanca2 = VentanaBlanca2(root)

        print("🔄 Creando ventana transparente...")
        ventana_transparente = VentanaTransparente(root)

        print("🔄 Creando ventana pequeña...")
        ventana_pequena = VentanaPequena(root)

        print("✅ TODAS las ventanas creadas exitosamente")
        
        # CONEXIÓN BIDIRECCIONAL
        mouse_app.app_bloqueo = app_bloqueo
        app_bloqueo.mouse_app = mouse_app
        
        # CONECTAR TODAS LAS VENTANAS AL CONTROL DE VISIBILIDAD
        control_visibilidad.set_apps(app_bloqueo, mouse_app, bloqueador_pantalla, 
                                   ventana_blanca, ventana_blanca2, ventana_transparente, ventana_pequena)
        app_bloqueo.control_visibilidad = control_visibilidad
        
        # INICIALIZAR CONTADOR EN 0 AL INICIAR EL PROGRAMA
        ventana_blanca.actualizar_contador(0, 0)
        
        root.deiconify()
        
        # ✅ MOSTRAR VENTANA PEQUEÑA AL INICIAR (después de 2 segundos)
        root.after(2000, ventana_pequena.mostrar)
        
        def enfocar_mouse_inicio():
            try:
                mouse_app.root_mouse.lift()
                mouse_app.root_mouse.focus_force()
                mouse_app.entrada_mouse.focus()
            except Exception:
                pass
        
        root.after(1000, enfocar_mouse_inicio)
        letrero_temporal.mostrar_letrero("🚀 INICIANDO SISTEMA DE ESCANEO...", 2000)
        
        root.mainloop()
        
    except Exception as e:
        print(f"Error: {e}")