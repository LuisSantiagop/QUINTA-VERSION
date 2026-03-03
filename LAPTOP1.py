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

import sys
import os
from pathlib import Path

def obtener_ruta_base():
    """
    Obtiene la ruta base donde está el .exe o el script - VERSIÓN CORREGIDA
    """
    try:
        if getattr(sys, 'frozen', False):
            # Estamos ejecutando como .exe
            base_path = Path(sys.executable).parent
        else:
            # Estamos ejecutando como script
            base_path = Path(__file__).parent
        
        print(f"📍 Ruta base detectada: {base_path}")
        return base_path
    except Exception as e:
        print(f"⚠️ Error obteniendo ruta base: {e}")
        return Path.cwd()

def verificar_archivos_requeridos():
    """
    Verifica que los archivos requeridos estén presentes
    """
    base_path = obtener_ruta_base()
    
    archivos_requeridos = [
        'Etiqueta AUDI interna.xls',
        'Etiqueta AUDI interna.xlsx'  # Busca ambas extensiones
    ]
    
    archivos_encontrados = []
    
    for archivo in archivos_requeridos:
        ruta_archivo = base_path / archivo
        if ruta_archivo.exists():
            archivos_encontrados.append(str(ruta_archivo))
            print(f"✅ Archivo encontrado: {ruta_archivo}")
    
    if not archivos_encontrados:
        mensaje = f"""
❌ ERROR: No se encontró el archivo de datos requerido.

Por favor, asegúrate de que uno de estos archivos esté en la misma carpeta que el ejecutable:
- Etiqueta AUDI interna.xls
- Etiqueta AUDI interna.xlsx

Carpeta actual: {base_path}
"""
        print(mensaje)
        # Mostrar mensaje en GUI si es posible
        try:
            import tkinter as tk
            from tkinter import messagebox
            root = tk.Tk()
            root.withdraw()
            messagebox.showerror("Error - Archivo No Encontrado", mensaje)
            root.destroy()
        except:
            pass
        
        return False
    
    return True

# MODIFICA tu función recurso_absoluto para que use la nueva lógica:
def recurso_absoluto(nombre_archivo):
    """
    Versión definitiva para .exe
    """
    try:
        if getattr(sys, 'frozen', False):
            # 1. Buscar en carpeta del .exe
            base_path = Path(sys.executable).parent
            ruta_base = base_path / nombre_archivo
            
            if ruta_base.exists():
                return str(ruta_base)
            
            # 2. Buscar en recursos empaquetados (_MEIPASS)
            if hasattr(sys, '_MEIPASS'):
                ruta_meipass = Path(sys._MEIPASS) / nombre_archivo
                if ruta_meipass.exists():
                    return str(ruta_meipass)
            
            # 3. Crear archivos que se generan automáticamente
            if nombre_archivo in ['codigos_escaneados.csv', 'estado_bloqueo.txt', 
                                'meta_value.txt', 'config.json']:
                ruta_base.parent.mkdir(parents=True, exist_ok=True)
                ruta_base.touch()
                return str(ruta_base)
            
            return str(ruta_base)
        else:
            # Modo script
            return nombre_archivo
    except Exception as e:
        print(f"Error en recurso_absoluto: {e}")
        return nombre_archivo





# ========== CONFIGURACIÓN PARA .EXE ==========
if getattr(sys, 'frozen', False):
    sys.stdout = open(os.devnull, 'w')
    sys.stderr = open(os.devnull, 'w')

pyautogui.FAILSAFE = False
pyautogui.PAUSE = 0


# ---------- CONFIGURACIÓN ----------
CONTRASENA_CORRECTA = "admin123"
ARCHIVO_CODIGOS = "codigos_escaneados.csv"
ARCHIVO_OCULTO = "codigos_backup_hidden.db"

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
        self.ventana_control.geometry("300x250+1100+100")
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
        
        cb_principal = tk.Checkbutton(check_frame, text="Ventana Principal", 
                                   variable=self.var_principal,
                                   command=self.toggle_ventana_principal,
                                   fg="white", bg="#2b2b2b", 
                                   selectcolor="#444444",
                                   activebackground="#2b2b2b",
                                   activeforeground="white",
                                   font=("Segoe UI", 10))
        cb_principal.pack(anchor="w", pady=8)
        
        cb_mouse = tk.Checkbutton(check_frame, text="Ventana MOUSE", 
                                 variable=self.var_mouse,
                                 command=self.toggle_ventana_mouse,
                                 fg="white", bg="#2b2b2b",
                                 selectcolor="#444444",
                                 activebackground="#2b2b2b",
                                 activeforeground="white",
                                 font=("Segoe UI", 10))
        cb_mouse.pack(anchor="w", pady=8)
        
        cb_blanca = tk.Checkbutton(check_frame, text="Ventana Blanca", 
                                 variable=self.var_blanca,
                                 command=self.toggle_ventana_blanca,
                                 fg="white", bg="#2b2b2b",
                                 selectcolor="#444444",
                                 activebackground="#2b2b2b",
                                 activeforeground="white",
                                 font=("Segoe UI", 10))
        cb_blanca.pack(anchor="w", pady=8)
        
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
    
    def set_apps(self, app_bloqueo, mouse_app, bloqueador_pantalla, ventana_blanca=None):
        self.app_bloqueo = app_bloqueo
        self.mouse_app = mouse_app
        self.bloqueador_pantalla = bloqueador_pantalla
        self.ventana_blanca = ventana_blanca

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
            
            if messagebox.askyesno("Confirmar", f"¿Estás seguro de eliminar el código de la sesión:\n{codigo}?"):
                if self.eliminar_codigo_sesion_actual(numero, codigo):
                    self.cargar_sesion_actual()
                    messagebox.showinfo("Éxito", f"Código '{codigo}' eliminado de la sesión actual")
        else:
            messagebox.showerror("Error", "Formato de código inválido")
    
    def eliminar_codigo_sesion_actual(self, numero, codigo):
        try:
            if hasattr(self.app_bloqueo, 'codigos'):
                if codigo in self.app_bloqueo.codigos:
                    self.app_bloqueo.codigos.remove(codigo)
                    
                    self.app_bloqueo.lista.delete(0, tk.END)
                    for i, cod in enumerate(self.app_bloqueo.codigos, 1):
                        self.app_bloqueo.lista.insert(tk.END, f"{i}. {cod}")
                    
                    if len(self.app_bloqueo.codigos) < self.app_bloqueo.meta:
                        self.app_bloqueo.entry.config(state=tk.NORMAL)
                    
                    return True
            return False
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo eliminar el código de la sesión: {str(e)}")
            return False
    
    def eliminar_codigo_archivo(self, codigo_eliminar):
        try:
            archivo_path = recurso_absoluto(ARCHIVO_CODIGOS)
            
            codigos_guardar = []
            with open(archivo_path, "r", encoding="utf-8") as f:
                lector = csv.reader(f)
                for fila in lector:
                    if fila and fila[0].strip() and fila[0] != codigo_eliminar:
                        codigos_guardar.append(fila)
            
            with open(archivo_path, "w", newline="", encoding="utf-8") as f:
                escritor = csv.writer(f)
                for fila in codigos_guardar:
                    escritor.writerow(fila)
            
            messagebox.showinfo("Éxito", f"Código '{codigo_eliminar}' eliminado del historial")
            return True
            
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo eliminar el código: {str(e)}")
            return False

# ---------- FUNCIONES DE ARCHIVO ----------
def cargar_codigos_guardados():
    codigos = set()
    try:
        archivo_path = recurso_absoluto(ARCHIVO_CODIGOS)
        
        if os.path.exists(archivo_path):
            with open(archivo_path, "r", encoding="utf-8") as f:
                lector = csv.reader(f)
                for fila in lector:
                    if fila and fila[0].strip():
                        codigos.add(fila[0])
        else:
            with open(archivo_path, "w", encoding="utf-8") as f:
                pass
            
    except Exception:
        pass
    return codigos

def guardar_codigo(codigo):
    try:
        if not codigo or not codigo.strip():
            return
            
        archivo_path = recurso_absoluto(ARCHIVO_CODIGOS)
        
        directorio = os.path.dirname(archivo_path)
        if directorio and not os.path.exists(directorio):
            os.makedirs(directorio, exist_ok=True)
        
        with open(archivo_path, "a", newline="", encoding="utf-8") as f:
            escritor = csv.writer(f)
            escritor.writerow([codigo, datetime.now().isoformat()])
            
    except Exception:
        pass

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
                if fila and fila[0].strip() and fila[0] not in codigos_a_eliminar:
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

def copiar_excel_si_no_existe():
    """Copia el Excel desde los recursos a la carpeta del .exe si no existe"""
    if getattr(sys, 'frozen', False):
        try:
            base_path = obtener_ruta_base()
            archivo_destino = base_path / 'Etiqueta AUDI interna.xls'
            
            # Si ya existe, no hacer nada
            if archivo_destino.exists():
                return True
                
            # Intentar copiar desde recursos
            try:
                origen_path = Path(sys._MEIPASS) / 'Etiqueta AUDI interna.xls'
                if origen_path.exists():
                    shutil.copy2(origen_path, archivo_destino)
                    print(f"✅ Excel copiado a: {archivo_destino}")
                    return True
            except Exception as e:
                print(f"⚠️ No se pudo copiar Excel: {e}")
                
        except Exception as e:
            print(f"⚠️ Error en copiar_excel_si_no_existe: {e}")
    
    return False

# ---------- CLASE MOUSE APP SEPARADA ----------
class MouseApp:
    def __init__(self, parent=None, control_visibilidad=None):
        self.df = None
        self.lista_codigos = []
        self.excel_path = recurso_absoluto('Etiqueta AUDI interna.xls')
        self.columna_codigos = 'Codigo cliente'
        self.control_visibilidad = control_visibilidad
        self.inicializar_datos()
        self.crear_ventana_mouse(parent)
        
    def inicializar_datos(self):
        """Versión robusta para .exe"""
        print("🔍 INICIANDO CARGA DE DATOS...")
        
        self.df = pd.DataFrame()
        self.lista_codigos = []
        
        # LISTA DE ARCHIVOS A BUSCAR (en orden de prioridad)
        archivos_posibles = [
            'Etiqueta AUDI interna.xls',
            'Etiqueta AUDI interna.xlsx',
            'datos.xls',
            'datos.xlsx'
        ]
        
        for archivo in archivos_posibles:
            ruta_archivo = recurso_absoluto(archivo)
            print(f"Buscando: {ruta_archivo}")
            
            if os.path.exists(ruta_archivo):
                try:
                    self.df = pd.read_excel(ruta_archivo)
                    print(f"✅ Excel cargado: {ruta_archivo}")
                    print(f"📊 Filas: {len(self.df)}")
                    
                    # Procesar datos
                    self.procesar_dataframe()
                    return True
                    
                except Exception as e:
                    print(f"❌ Error cargando {ruta_archivo}: {e}")
                    continue
        
        # SI NO ENCUENTRA ARCHIVOS, MOSTRAR MENSAJE CLARO
        mensaje = """
    ❌ NO SE ENCONTRÓ EL ARCHIVO DE DATOS

    El programa necesita uno de estos archivos en la misma carpeta:
    - Etiqueta AUDI interna.xls
    - Etiqueta AUDI interna.xlsx

    Por favor, coloque el archivo en la misma carpeta que el ejecutable.
    """
        print(mensaje)
        messagebox.showerror("Error - Archivo No Encontrado", mensaje)
        return False

    def procesar_dataframe(self):
        """Procesa el DataFrame cargado - VERSIÓN SIMPLIFICADA"""
        if self.df.empty:
            print("⚠️ DataFrame vacío")
            self.lista_codigos = []
            return
        
        print("📋 Procesando DataFrame...")
        print(f"Columnas disponibles: {list(self.df.columns)}")
        
        # BUSCAR COLUMNA DE CÓDIGOS
        columnas_codigo = ['Codigo cliente', 'Código cliente', 'Codigo', 'Código', 'codigo_cliente']
        columna_encontrada = None
        
        for columna in columnas_codigo:
            if columna in self.df.columns:
                columna_encontrada = columna
                break
        
        if columna_encontrada:
            print(f"✅ Columna encontrada: '{columna_encontrada}'")
            self.columna_codigos = columna_encontrada
            
            # CARGAR CÓDIGOS
            self.lista_codigos = []
            for codigo in self.df[columna_encontrada]:
                if pd.notna(codigo) and str(codigo).strip():
                    codigo_limpio = str(codigo).strip().upper()
                    self.lista_codigos.append(codigo_limpio)
            
            print(f"📝 {len(self.lista_codigos)} códigos cargados")
            
            # MOSTRAR ALGUNOS CÓDIGOS PARA VERIFICACIÓN
            if self.lista_codigos:
                print("🔍 Primeros 3 códigos:")
                for i, codigo in enumerate(self.lista_codigos[:3]):
                    print(f"   {i+1}. {codigo}")
        else:
            print("❌ No se encontró columna de códigos")
            self.lista_codigos = []

    def procesar_dataframe(self):
        """Procesa el DataFrame cargado"""
        if self.df.empty:
            print("⚠️ DataFrame vacío")
            return
            
        print("📋 Procesando columnas del DataFrame...")
        print(f"Columnas disponibles: {list(self.df.columns)}")
        
        # Buscar columna de códigos
        columnas_posibles = [
            'Codigo cliente', 'Código cliente', 'Codigo', 'Código', 
            'codigo_cliente', 'Código Cliente', 'CODIGO'
        ]
        
        for columna in columnas_posibles:
            if columna in self.df.columns:
                self.columna_codigos = columna
                print(f"✅ Columna encontrada: '{columna}'")
                
                # Cargar códigos
                self.lista_codigos = [
                    self.normalizar_codigo_para_busqueda(str(codigo)) 
                    for codigo in self.df[columna] 
                    if pd.notna(codigo) and str(codigo).strip()
                ]
                print(f"📝 {len(self.lista_codigos)} códigos cargados")
                
                # Mostrar primeros códigos para verificación
                if self.lista_codigos:
                    print(f"🔍 Primeros 3 códigos: {self.lista_codigos[:3]}")
                return
        
        print("❌ No se encontró columna de códigos")
        self.lista_codigos = []

    def procesar_dataframe(self):
        """Procesa el DataFrame después de cargarlo"""
        if self.df.empty:
            print("⚠️ DataFrame vacío, no hay datos para procesar")
            return
            
        print(f"📊 Procesando DataFrame con {len(self.df)} filas")
        
        # Buscar columna de códigos
        columnas_posibles = [
            'Codigo cliente', 'Código cliente', 'Codigo', 'Código', 
            'codigo_cliente', 'Código Cliente', 'CODIGO', 'CÓDIGO',
            'Part Number', 'PartNumber', 'PART NUMBER'
        ]
        
        columna_encontrada = None
        for columna in columnas_posibles:
            if columna in self.df.columns:
                columna_encontrada = columna
                break
        
        if columna_encontrada:
            self.columna_codigos = columna_encontrada
            # Limpiar y normalizar códigos
            self.lista_codigos = []
            for codigo in self.df[self.columna_codigos]:
                try:
                    codigo_str = str(codigo).strip()
                    if codigo_str and codigo_str != 'nan':
                        codigo_normalizado = self.normalizar_codigo_para_busqueda(codigo_str)
                        self.lista_codigos.append(codigo_normalizado)
                except Exception as e:
                    print(f"⚠️ Error procesando código {codigo}: {e}")
            
            print(f"✅ {len(self.lista_codigos)} códigos cargados de '{columna_encontrada}'")
            if self.lista_codigos:
                print(f"📝 Primeros 5 códigos: {self.lista_codigos[:5]}")
        else:
            print(f"❌ No se encontró columna de códigos. Columnas disponibles: {list(self.df.columns)}")
            self.lista_codigos = []

    def crear_ventana_mouse(self, parent):
        self.root_mouse = tk.Toplevel(parent)
        self.root_mouse.title("MOUSE SCAN APP")
        self.root_mouse.geometry("550x140+20+530") #MOUSE
        self.root_mouse.overrideredirect(True)
        self.root_mouse.attributes("-topmost", True)
        self.root_mouse.protocol("WM_DELETE_WINDOW", self.intentar_cerrar_mouse)
        self.root_mouse.resizable(False, False)
        self.root_mouse.configure(bg="SystemButtonFace")

        etiqueta = ttk.Label(self.root_mouse, text="🔍 Codigo de Parte:", font=("Segoe UI", 14))
        etiqueta.pack(pady=10)

        self.entrada_mouse = ttk.Entry(self.root_mouse, font=("Consolas", 14))
        self.entrada_mouse.pack(ipady=5, padx=20, fill="x")
        self.entrada_mouse.focus()
        self.entrada_mouse.bind("<Return>", self.procesar_codigo)

        self.resultado_mouse = ttk.Label(self.root_mouse, text="", font=("Segoe UI", 12), foreground="blue")
        self.resultado_mouse.pack(pady=10)

        threading.Thread(target=self.observar_estado_bloqueo, daemon=True).start()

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
            return None
        
        try:
            # Primero normalizar el código de búsqueda
            codigo_busqueda = self.normalizar_codigo_para_busqueda(codigo_limpio)
            
            resultado = process.extractOne(codigo_busqueda, self.lista_codigos)
            
            # Si no hay coincidencias, extractOne devuelve None
            if resultado is None:
                return None
                
            mejor_match, score = resultado
            
            print(f"🔍 Búsqueda: '{codigo_busqueda}' -> Mejor match: '{mejor_match}' (Score: {score})")
            
            if score > 70:
                try:
                    # Buscar el índice en el DataFrame usando el código normalizado
                    for idx, codigo_df in enumerate(self.df[self.columna_codigos]):
                        codigo_df_normalizado = self.normalizar_codigo_para_busqueda(str(codigo_df))
                        if codigo_df_normalizado == mejor_match:
                            index = idx
                            break
                    else:
                        return None

                    std_pack = None
                    try:
                        std_pack_raw = self.df.loc[index, 'STD Pack']
                        if pd.isna(std_pack_raw):
                            std_pack = None
                        else:
                            try:
                                std_pack = int(std_pack_raw)
                            except Exception:
                                std_pack = std_pack_raw
                    except Exception:
                        std_pack = None

                    try:
                        if std_pack is not None:
                            meta_path = recurso_absoluto("meta_value.txt")
                            with open(meta_path, "w", encoding="utf-8") as f:
                                f.write(str(std_pack))
                        else:
                            if os.path.exists("meta_value.txt"):
                                os.remove("meta_value.txt")
                    except Exception:
                        pass

                    return index + 1  # +1 porque Excel usa base 1
                except Exception as e:
                    print(f"Error procesando match: {e}")
                    return None
            return None
        except Exception as e:
            print(f"Error en buscar_mejor_codigo: {e}")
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
                if coincidencia_chars >= 9:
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

    def procesar_codigo(self, event=None):
        codigo = self.entrada_mouse.get().strip()
        if not codigo:
            return

        print(f"📥 Código recibido: '{codigo}'")
        
        codigo_limpio = self.limpiar_codigo(codigo)
        codigo_formateado = self.formatear_codigo(codigo_limpio)
        print(f"🔄 Código limpiado: '{codigo_limpio}', formateado: '{codigo_formateado}'")
        
        # VERIFICACIÓN DE DEBUG
        self.verificar_posiciones(codigo_formateado)
        
        numero = self.buscar_mejor_codigo(codigo_formateado)

        if numero is not None:
            print(f"🎯 Número final enviado a NiceLabel: {numero}")
            ok = self.enviar_a_nicelabel(numero)
            if ok:
                self.resultado_mouse.config(text=f"✅ Código enviado: Fila {numero}", foreground="green")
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
                self.resultado_mouse.config(text="❌ No se pudo enviar el código", foreground="red")
        else:
            self.resultado_mouse.config(text="❌ Código no encontrado", foreground="red")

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
        if not self.enfocar_nicelabel():
            return False

        pyautogui.moveTo(206, 703, duration=0.3)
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

        return True

    def enviar_a_nicelabel(self, numero):
        return self.enviar_con_doble_clic(numero)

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
                ventana_cierre.destroy()
                self.root_mouse.destroy()
                os._exit(0)
            else:
                messagebox.showerror("Error", "Contraseña incorrecta")
                entry.delete(0, tk.END)
                entry.focus()

        ventana_cierre = tk.Toplevel(self.root_mouse)
        ventana_cierre.title("Cerrar MOUSE")
        ventana_cierre.geometry("300x120+600+350")
        ventana_cierre.grab_set()
        ventana_cierre.resizable(False, False)
        ventana_cierre.attributes("-topmost", True)

        label = ttk.Label(ventana_cierre, text="Ingresa la contraseña para cerrar:")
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
    hwnd_nice = ventana_nicelabel()
    if hwnd_nice and enfocar(hwnd_nice):
        pyautogui.press('tab', presses=1, interval=0.1)
        time.sleep(0.2)
        pyautogui.press('enter')
        time.sleep(0.2)
        pyautogui.press('tab', presses=13, interval=0.1)
        time.sleep(0.2)

        if ventana_escaner:
            hwnd_escaner = ventana_escaner.winfo_id()
            try:
                win32gui.ShowWindow(hwnd_escaner, win32con.SW_RESTORE)
                win32gui.SetForegroundWindow(hwnd_escaner)
                win32gui.BringWindowToTop(hwnd_escaner)
            except Exception:
                pass
    else:
        messagebox.showerror("Error", "No se encontró la ventana de NiceLabel abierta")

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

# ---------- CLASE APP BLOQUEO PRINCIPAL ----------
class AppBloqueo:
    def __init__(self, root, cantidad=5, control_visibilidad=None):
        self.root = root
        self.historial = HistorialManager(self.root)
        self.codigos = []
        self.meta = cantidad
        self.parte_fija = None
        self.codigos_guardados = cargar_codigos_guardados()
        self.control_visibilidad = control_visibilidad

        self.root.title("Escáner de Códigos")
        self.root.geometry("1370x220+0+0")  #IMPRESION
        self.root.configure(bg="#f5f5f5")
        self.root.attributes("-topmost", True)
        self.root.overrideredirect(True)
        self.root.protocol("WM_DELETE_WINDOW", self.intentar_cerrar)

        style = ttk.Style()
        style.configure("TButton", font=("Segoe UI", 11), padding=6)
        style.configure("TEntry", font=("Segoe UI", 12))
        style.configure("TLabel", font=("Segoe UI", 12), background="#f5f5f5")

        main_frame = tk.Frame(self.root, bg="#f5f5f5", padx=20, pady=10)
        main_frame.pack(expand=True, fill="both")

        self.bloque_frame = tk.Frame(main_frame, bg="#ffffff", width=400, relief=tk.RIDGE, bd=2)
        self.bloque_frame.pack(side="left", fill="y", padx=(0, 20), pady=5)

        tk.Label(self.bloque_frame, text="🔐 Sistema Bloqueado", font=("Segoe UI", 16, "bold"), bg="white").pack(pady=(15, 5))
        tk.Label(self.bloque_frame, text="Ingresa la contraseña para salir", font=("Segoe UI", 11), bg="white").pack(pady=2)

        self.entry_pass = ttk.Entry(self.bloque_frame, show="*")
        self.entry_pass.pack(pady=10, padx=10, fill="x")
        self.entry_pass.focus()
        self.entry_pass.bind("<Return>", self.validar_contrasena)

        ttk.Button(self.bloque_frame, text="Desbloquear", command=self.validar_contrasena).pack(pady=(0, 20))

        self.escaner_frame = tk.Frame(main_frame, bg="#f5f5f5")
        self.escaner_frame.pack(side="left", expand=True, fill="both", padx=20, pady=5)

        # NUEVO: LETRERO DE PARTE FIJA
        self.frame_parte_fija = tk.Frame(self.escaner_frame, bg="#e8f4fd", relief=tk.RIDGE, bd=2)
        self.frame_parte_fija.pack(fill="x", pady=(0, 10))
        
        self.label_instruccion = ttk.Label(self.frame_parte_fija, 
                                         text="🔍 Esperando Número de Parte...",
                                         font=("Segoe UI", 12, "bold"),
                                         background="#e8f4fd")
        self.label_instruccion.pack(pady=(8, 2))
        
        self.label_parte_fija = ttk.Label(self.frame_parte_fija, 
                                        text="NINGUNO",
                                        font=("Consolas", 32, "bold"), 
                                        foreground="red",
                                        background="#e8f4fd")
        self.label_parte_fija.pack(pady=(2, 8))

        try:
            img = Image.open(recurso_absoluto("logo.png"))
            img = img.resize((150, 50), Image.Resampling.LANCZOS)
            self.logo_img = ImageTk.PhotoImage(img)
            lbl_logo = tk.Label(self.escaner_frame, image=self.logo_img, bg="#f5f5f5")
            lbl_logo.pack(side="left", anchor="nw", padx=(0,5), pady=(0,5))
        except Exception:
            pass

        top_frame = tk.Frame(self.escaner_frame, bg="#f5f5f5")
        top_frame.pack(fill="x", pady=(0, 10), padx=(0, 10))
#MODIFICACION DE LETREROS 
        self.label_meta = ttk.Label(top_frame, text=f"🧾 Escanea {self.meta} códigos:", font=("Segoe UI", 14, "bold"))
        self.label_meta.pack(side="left")

        botones_derecha = tk.Frame(top_frame, bg="#f5f5f5")
        botones_derecha.pack(side="right")

        btn_historial = ttk.Button(botones_derecha, text="📚historial", command=self.historial.mostrar_historial)
        btn_historial.pack(side="left", padx=(0, 10))

        btn_modificar = ttk.Button(botones_derecha, text="⚙Cambiar cantidad", command=self.pedir_contrasena_modificar)
        btn_modificar.pack(side="left", padx=(0, 10))

        btn_buscar = ttk.Button(botones_derecha, text="🔍 Buscar/Eliminar", 
                               command=self.mostrar_buscador)
        btn_buscar.pack(side="left", padx=(0, 10))

        btn_control = ttk.Button(botones_derecha, text="👁 Control de vista", 
                                command=self.mostrar_control)
        btn_control.pack(side="left", padx=(0, 10))

        btn_resetear = ttk.Button(botones_derecha, text="🔄Restablecimiento de sesión", 
                                 command=self.solicitar_resetear_sesion,
                                 style="Warning.TButton")
        btn_resetear.pack(side="left")

        self.entry = ttk.Entry(self.escaner_frame)
        self.entry.pack(fill="x", pady=5)
        self.entry.focus()
        self.entry.bind("<Return>", self.agregar_codigo)
        

        self.lista = tk.Listbox(self.escaner_frame, height=6, font=("Segoe UI", 11))
        self.lista.pack(pady=(0, 10), fill="both")

        style.configure("Warning.TButton", background="#f0ad4e", foreground="white")
        
        threading.Thread(target=self.observar_cambios_meta, daemon=True).start()
        threading.Thread(target=self.observar_estado_bloqueo, daemon=True).start()

    def establecer_parte_fija_desde_mouse(self, parte_fija):
        """Establece la parte fija detectada por MOUSE y la muestra en el letrero"""
        # Asegurarse de que la parte fija tenga máximo 12 caracteres
        if len(parte_fija) > 12:
            parte_fija = parte_fija[:12]
        
        self.parte_fija = parte_fija
        
        # DEBUG
        print(f"✅ PARTE FIJA ESTABLECIDA: {parte_fija}")
        
        # Actualizar el letrero visible
        self.label_instruccion.config(text="✅ Número de parte detectado - Escanea los códigos que contengan:")
        self.label_parte_fija.config(text=parte_fija, foreground="green")
        
        # Actualizar contador en ventana blanca
        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_blanca'):
            self.control_visibilidad.ventana_blanca.actualizar_contador(self.meta, 0)

    def extraer_parte_fija(self, codigo):
        """Extrae la parte fija inteligentemente para validación"""
        codigo_limpio = re.sub(r'[^\w]', '', codigo.upper())
        
        if self.parte_fija and self.parte_fija in codigo_limpio:
            return self.parte_fija
        
        # Si no hay parte fija establecida, detectarla
        patron = r'(8M[ABCMS])\s*(\d{3})\s*(\d{3})\s*([A-Z0-9]{3})'
        match = re.search(patron, codigo)
        
        if match:
            parte1 = match.group(1)
            parte2 = match.group(2)
            parte3 = match.group(3)
            parte4 = match.group(4)
            return f"{parte1}{parte2}{parte3}{parte4}"
        
        return codigo_limpio[:14]

    def validar_contra_parte_fija(self, codigo):
        """Valida que el código contenga la parte fija establecida - VERSIÓN CORREGIDA"""
        if not self.parte_fija:
            return False, "No se ha detectado formato desde MOUSE"
        
        print(f"🔍 VALIDACIÓN ORIGINAL: '{codigo}'")
        print(f"🔍 PARTE FIJA: '{self.parte_fija}'")
        
        # LIMPIAR SOLO CARACTERES ESPECIALES, MANTENER ESPACIOS
        # Eliminar solo paréntesis, símbolos, etc. pero mantener espacios y letras/números
        codigo_limpio = re.sub(r'[^\w\s]', '', codigo.upper())  # ← CORREGIDO: mantener espacios
        codigo_limpio = codigo_limpio.strip()
        
        print(f"🔍 CÓDIGO LIMPIO (con espacios): '{codigo_limpio}'")
        
        # Buscar la parte fija dentro del código (con o sin espacios)
        parte_fija_sin_espacios = re.sub(r'\s+', '', self.parte_fija.upper())
        codigo_sin_espacios = re.sub(r'\s+', '', codigo_limpio.upper())
        
        print(f"🔍 COMPARACIÓN: '{parte_fija_sin_espacios}' in '{codigo_sin_espacios}'")
        
        if parte_fija_sin_espacios in codigo_sin_espacios:
            return True, "OK"
        else:
            # MOSTRAR MENSAJE MÁS CLARO
            mensaje = f"""El código escaneado no coincide con el formato requerido.

    Formato esperado: {self.parte_fija}
    Código recibido: {codigo}

    Solo se aceptan códigos que contengan: {self.parte_fija}"""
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
                self.resetear_sesion_completo()  # Llamar directamente sin verificación
            else:
                messagebox.showerror("Error", "Contraseña incorrecta")
                entry_pass.delete(0, tk.END)
                entry_pass.focus()
                
        entry_pass.bind("<Return>", lambda e: verificar())
        ttk.Button(ventana_pass, text="Aceptar", command=verificar).pack(pady=10)

    def resetear_sesion_completo(self):
        # Eliminar la verificación de códigos vacíos para que siempre funcione
        if messagebox.askyesno("Confirmar Reset", 
                            "¿Estás seguro de resetear la sesión completa?\n\n"
                            "Se limpiarán todos los códigos de la sesión actual y se reseteará el formato."):
            
            # Guardar códigos a eliminar solo si existen
            codigos_a_eliminar = self.codigos.copy() if self.codigos else []
            
            # Resetear la sesión actual
            self.codigos.clear()
            self.lista.delete(0, tk.END)
            self.entry.config(state=tk.NORMAL)
            self.entry.delete(0, tk.END)  # ← NUEVO: Limpiar el campo de entrada
            self.entry.focus()
            self.parte_fija = None
            
            # Resetear el letrero
            self.label_instruccion.config(text="🔍 Esperando el Número de parte...")
            self.label_parte_fija.config(text="NINGUNO", foreground="red")
            
            # Actualizar contador en ventana blanca
            if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_blanca'):
                self.control_visibilidad.ventana_blanca.actualizar_contador(self.meta, 0)
            
            # Solo intentar eliminar del CSV si hay códigos
            if codigos_a_eliminar:
                if eliminar_codigos_del_csv(codigos_a_eliminar):
                    messagebox.showinfo("Éxito", 
                                    f"Sesión reseteada completamente.\n"
                                    f"Se eliminaron {len(codigos_a_eliminar)} códigos del historial.")
                else:
                    messagebox.showwarning("Advertencia", 
                                        "Sesión reseteada, pero hubo un error al eliminar algunos códigos del historial.")
            else:
                messagebox.showinfo("Éxito", "Sesión reseteada completamente.")
            
            # Recargar códigos guardados
            self.codigos_guardados = cargar_codigos_guardados()
            
            # Cambiar estado para reactivar MOUSE
            with open(recurso_absoluto("estado_bloqueo.txt"), "w", encoding="utf-8") as f:
                f.write("MOUSE_ACTIVO")
            
            # Enfocar MOUSE
            if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'mouse_app'):
                try:
                    self.control_visibilidad.mouse_app.root_mouse.lift()
                    self.control_visibilidad.mouse_app.root_mouse.focus_force()
                    self.control_visibilidad.mouse_app.entrada_mouse.focus()
                except Exception:
                    pass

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
                                    # Actualizar contador en ventana blanca
                                    if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_blanca'):
                                        self.control_visibilidad.ventana_blanca.actualizar_contador(nueva_meta, len(self.codigos))
                            except ValueError:
                                pass
            except Exception:
                pass

            time.sleep(1)

    def _actualizar_label_meta(self):
        try:
            self.label_meta.config(text=f"🧾 Escanea {self.meta} códigos:")
        except Exception:
            pass

    def validar_contrasena(self, event=None):
        if self.entry_pass.get() == CONTRASENA_CORRECTA:
            self.root.destroy()
            os._exit(0)
        else:
            messagebox.showerror("Contraseña incorrecta", "La contraseña ingresada no es válida.")
            self.entry_pass.delete(0, tk.END)
            self.entry_pass.focus()

    def agregar_codigo(self, event=None):
        codigo = self.entry.get().strip()
        
        print(f"🔍 CÓDIGO RECIBIDO: '{codigo}'")
        
        if not codigo:
            return

        # LIMPIAR SOLO CARACTERES ESPECIALES, MANTENER ESPACIOS
        codigo_limpio = re.sub(r'[^\w\s]', '', codigo)
        codigo_limpio = codigo_limpio.strip()
        
        print(f"🔍 CÓDIGO LIMPIO: '{codigo_limpio}'")

        # Verificar si MOUSE ya detectó una parte fija
        if not hasattr(self, 'parte_fija') or not self.parte_fija:
            self.mostrar_mensaje_emergente("ESPERANDO MOUSE", 
                                        "Primero escanea un código en la ventana MOUSE para detectar el formato.")
            self.entry.delete(0, tk.END)
            self.entry.focus()
            return

        # Validar contra la parte fija
        es_valido, mensaje = self.validar_contra_parte_fija(codigo_limpio)
        
        print(f"🔍 RESULTADO VALIDACIÓN: {es_valido}")
        
        if not es_valido:
            self.mostrar_mensaje_emergente("CÓDIGO INVÁLIDO", mensaje)
            self.entry.delete(0, tk.END)
            self.entry.focus()
            return

        # Recargar códigos guardados
        self.codigos_guardados = cargar_codigos_guardados()

        # ✅ VERIFICAR SI YA FUE ESCANEADO ANTERIORMENTE (EN HISTORIAL)
        if codigo_limpio in self.codigos_guardados:
            self.mostrar_mensaje_emergente("CÓDIGO YA ESCANEADO", 
                                        f"""⚠️ ESTE CÓDIGO YA FUE ESCANEADO PREVIAMENTE

    📋 CÓDIGO: {codigo_limpio}

    🚫 NO SE PUEDE ESCANEAR EL MISMO CÓDIGO MÚLTIPLES VECES

    📝 Este código ya existe en el historial de escaneos.
    Por favor, escanee un código diferente.""")
            self.entry.delete(0, tk.END)
            self.entry.focus()
            return

        if not self.codigos:
            # PRIMER CÓDIGO EN BLOQUEO
            self.codigos.append(codigo_limpio)
            self.lista.insert(tk.END, f"1. {codigo_limpio}")
        else:
            # ✅ VERIFICAR SI YA FUE ESCANEADO EN ESTA SESIÓN (DUPLICADO)
            if codigo_limpio in self.codigos:
                self.mostrar_mensaje_emergente("CÓDIGO DUPLICADO", 
                                            f"""🔄 ESTE CÓDIGO YA FUE ESCANEADO EN ESTA SESIÓN

    📋 CÓDIGO: {codigo_limpio}

    📊 SESIÓN ACTUAL: {len(self.codigos)}/{self.meta} códigos escaneados

    🚫 No puede escanear el mismo código dos veces en la misma sesión.

    💡 Espere a completar la impresión actual o escanee un código diferente.""")
                self.entry.delete(0, tk.END)
                self.entry.focus()
                return

            self.codigos.append(codigo_limpio)
            self.lista.insert(tk.END, f"{len(self.codigos)}. {codigo_limpio}")

        guardar_codigo(codigo_limpio)
        self.codigos_guardados.add(codigo_limpio)
        self.entry.delete(0, tk.END)
        self.entry.focus()

        # Actualizar contador en ventana blanca
        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_blanca'):
            self.control_visibilidad.ventana_blanca.actualizar_contador(self.meta, len(self.codigos))

        if len(self.codigos) >= self.meta:
            self.entry.config(state=tk.DISABLED)
            self.imprimir_automatico()

    def mostrar_mensaje_emergente(self, titulo, mensaje):
        """Muestra un mensaje emergente que ES IMPOSIBLE DE IGNORAR"""
        # Crear una ventana emergente personalizada
        ventana_mensaje = tk.Toplevel(self.root)
        ventana_mensaje.title(titulo)
        ventana_mensaje.geometry("500x300+500+300")
        ventana_mensaje.configure(bg='#ffebee')
        ventana_mensaje.attributes("-topmost", True)
        ventana_mensaje.overrideredirect(False)
        ventana_mensaje.resizable(False, False)
        
        # Hacerla modal (obligar a interactuar)
        ventana_mensaje.grab_set()
        ventana_mensaje.focus_force()
        
        # Frame principal
        frame_principal = tk.Frame(ventana_mensaje, bg='#ffebee', padx=20, pady=20)
        frame_principal.pack(fill="both", expand=True)
        
        # Icono de advertencia
        icono_label = tk.Label(frame_principal, text="⚠️", font=("Arial", 24), 
                            bg='#ffebee', fg='#d32f2f')
        icono_label.pack(pady=(0, 10))
        
        # Título
        titulo_label = tk.Label(frame_principal, text=titulo, 
                            font=("Segoe UI", 16, "bold"), 
                            bg='#ffebee', fg='#d32f2f')
        titulo_label.pack(pady=(0, 15))
        
        # Mensaje
        mensaje_label = tk.Label(frame_principal, text=mensaje, 
                                font=("Segoe UI", 12), 
                                bg='#ffebee', fg='#333333',
                                justify="left", wraplength=400)
        mensaje_label.pack(pady=(0, 20))
        
        # Botón OK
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
        
        # También cerrar con Enter
        ventana_mensaje.bind("<Return>", lambda e: cerrar_mensaje())
        
        # Forzar que esté siempre arriba
        ventana_mensaje.lift()
        ventana_mensaje.attributes('-topmost', True)
        
        # Hacer sonido de alerta (opcional)
        try:
            import winsound
            winsound.MessageBeep(winsound.MB_ICONEXCLAMATION)
        except:
            pass

    def validar_contra_parte_fija(self, codigo):
        """Valida que el código contenga la parte fija establecida"""
        if not self.parte_fija:
            return False, "No se ha detectado formato desde MOUSE.\n\nPrimero escanee un código en la ventana MOUSE."
        
        print(f"🔍 VALIDACIÓN ORIGINAL: '{codigo}'")
        print(f"🔍 PARTE FIJA: '{self.parte_fija}'")
        
        # Convertir a mayúsculas y eliminar caracteres especiales
        codigo_upper = codigo.upper()
        parte_fija_upper = self.parte_fija.upper()
        
        # Eliminar espacios para comparación
        codigo_sin_espacios = re.sub(r'\s+', '', codigo_upper)
        parte_fija_sin_espacios = re.sub(r'\s+', '', parte_fija_upper)
        
        print(f"🔍 COMPARACIÓN: '{parte_fija_sin_espacios}' in '{codigo_sin_espacios}'")
        
        if parte_fija_sin_espacios in codigo_sin_espacios:
            return True, "OK"
        else:
            mensaje = f"""EL CÓDIGO ESCANEADO NO COINCIDE CON EL FORMATO REQUERIDO

    📋 FORMATO ESPERADO: {self.parte_fija}
    📥 CÓDIGO RECIBIDO: {codigo}

    🚫 SOLO SE ACEPTAN CÓDIGOS QUE CONTENGAN: {self.parte_fija}

    Por favor, escanee únicamente códigos que correspondan al formato detectado."""
            return False, mensaje

    def imprimir_automatico(self):
        aviso = tk.Toplevel(self.root)
        aviso.title("Imprimiendo")
        aviso.geometry("300x120+500+400")
        aviso.attributes("-topmost", True)
        aviso.grab_set()

        label = ttk.Label(aviso, text="Preparando impresión...")
        label.pack(pady=10)

        def cuenta(seg):
            if seg > 0:
                label.config(text=f"Imprimiendo en {seg} seg...")
                aviso.after(1000, cuenta, seg - 1)
            else:
                aviso.destroy()
                if exportar_excel_y_copia():
                    messagebox.showinfo("Éxito", "Archivo Excel exportado correctamente\nCopia de seguridad creada")
                
                imprimir_en_nicelabel(ventana_escaner=self.root)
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
        self.codigos.clear()
        self.lista.delete(0, tk.END)
        self.entry.config(state=tk.NORMAL)
        self.entry.focus()
        self.parte_fija = None
        # Resetear el letrero
        self.label_instruccion.config(text="🔍 Esperando detección de formato desde MOUSE...")
        self.label_parte_fija.config(text="NINGUNO", foreground="red")
        
        # Actualizar contador en ventana blanca
        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_blanca'):
            self.control_visibilidad.ventana_blanca.actualizar_contador(self.meta, 0)

    def pedir_contrasena_modificar(self):
        ventana = tk.Toplevel(self.root)
        ventana.title("Validación")
        ventana.geometry("300x130+500+300")
        ventana.attributes("-topmost", True)

        ttk.Label(ventana, text="Contraseña de administrador:").pack(pady=10)
        entry = ttk.Entry(ventana, show="*")
        entry.pack()
        entry.focus()

        def verificar():
            if entry.get() == CONTRASENA_CORRECTA:
                ventana.destroy()
                self.cambiar_cantidad()
            else:
                messagebox.showerror("Error", "Contraseña incorrecta")
                entry.delete(0, tk.END)

        entry.bind("<Return>", lambda e: verificar())
        ttk.Button(ventana, text="Aceptar", command=verificar).pack(pady=10)

    def cambiar_cantidad(self):
        ventana = tk.Toplevel(self.root)
        ventana.title("Nueva cantidad")
        ventana.geometry("300x150+500+320")
        ventana.attributes("-topmost", True)

        ttk.Label(ventana, text="Nueva cantidad de códigos:").pack(pady=10)
        cantidad_var = tk.IntVar()
        entry = ttk.Entry(ventana, textvariable=cantidad_var)
        entry.pack()
        entry.focus()

        def aplicar():
            nueva = cantidad_var.get()
            if nueva <= 0:
                messagebox.showerror("Error", "Cantidad inválida")
            else:
                self.meta = nueva
                self.label_meta.config(text=f"🧾 Escanea {self.meta} códigos:")
                self.resetear()
                ventana.destroy()

        entry.bind("<Return>", lambda e: aplicar())
        ttk.Button(ventana, text="Aplicar", command=aplicar).pack(pady=10)

    def intentar_cerrar(self):
        def validar():
            if entry.get() == CONTRASENA_CORRECTA:
                ventana_cierre.destroy()
                self.root.destroy()
                os._exit(0)
            else:
                messagebox.showerror("Error", "Contraseña incorrecta")
                entry.delete(0, tk.END)
                entry.focus()

        ventana_cierre = tk.Toplevel(self.root)
        ventana_cierre.title("Cerrar Programa")
        ventana_cierre.geometry("300x120+50+350")
        ventana_cierre.grab_set()
        ventana_cierre.resizable(False, False)
        ventana_cierre.attributes("-topmost", True)

        label = ttk.Label(ventana_cierre, text="Ingresa la contraseña para cerrar:")
        label.pack(pady=10)

        entry = ttk.Entry(ventana_cierre, show="*")
        entry.pack(padx=20, fill="x")
        entry.focus()
        entry.bind("<Return>", lambda e: validar())

        ttk.Button(ventana_cierre, text="Validar", command=validar).pack(pady=10)

# ---------- INICIALIZACIÓN ----------
def establecer_estado_inicial():
    estado_path = recurso_absoluto("estado_bloqueo.txt")
    with open(estado_path, "w", encoding="utf-8") as f:
        f.write("MOUSE_ACTIVO")

# ---------- VENTANA BLANCA FIJA ----------
class VentanaBlanca:
    def __init__(self, parent):
        self.parent = parent
        self.total_meta = 0
        self.actual_contador = 0
        self.crear_ventana_blanca()
        
    def crear_ventana_blanca(self):
        self.ventana = tk.Toplevel(self.parent)
        self.ventana.geometry("550x160+0+250") #VENTANA BLANCA 
        self.ventana.configure(bg='white')
        self.ventana.resizable(False, False)
        self.ventana.overrideredirect(True)
        self.ventana.attributes("-topmost", True)
        self.ventana.protocol("WM_DELETE_WINDOW", lambda: None)
        
        main_frame = tk.Frame(self.ventana, bg='white')
        main_frame.pack(fill="both", expand=True, padx=20, pady=20)
        
        # Contador principal - FALTANTES
        self.frame_contador = tk.Frame(main_frame, bg='white')
        self.frame_contador.pack(fill="x", pady=(0, 15))
        
        self.label_faltantes = tk.Label(self.frame_contador, 
                                      text="FALTAN POR ESCANEAR:",
                                      font=("Segoe UI", 16, "bold"),
                                      bg='white', fg='#d32f2f')
        self.label_faltantes.pack()
        
        self.contador_faltantes = tk.Label(self.frame_contador,
                                         text="0",
                                         font=("Segoe UI", 40, "bold"),
                                         bg='white', fg='#d32f2f')
        self.contador_faltantes.pack()
        
        # Información de total
        self.frame_total = tk.Frame(main_frame, bg='white')
        self.frame_total.pack(fill="x")
        
        self.label_total = tk.Label(self.frame_total,
                                  text="TOTAL A ESCANEAR: 0",
                                  font=("Segoe UI", 12),
                                  bg='white', fg='#666666')
        self.label_total.pack()
        
        self.ventana.deiconify()
        self.ventana.lift()
    
    def actualizar_contador(self, total_meta, actual_escaneados):
        """Actualiza el contador con el total y los escaneados actuales"""
        self.total_meta = total_meta
        self.actual_contador = actual_escaneados
        faltantes = total_meta - actual_escaneados
        
        # Actualizar contador de faltantes
        self.contador_faltantes.config(text=str(faltantes))
        
        # Actualizar información de total
        self.label_total.config(text=f"TOTAL A ESCANEAR: {total_meta}")
        
        # Cambiar color según el progreso
        if faltantes == 0:
            self.contador_faltantes.config(fg='#4CAF50')  # Verde cuando está completo
            self.label_faltantes.config(text="✅ COMPLETADO", fg='#4CAF50')
        elif faltantes <= total_meta * 0.2:  # Último 20%
            self.contador_faltantes.config(fg='#FF9800')  # Naranja
            self.label_faltantes.config(text="CASI COMPLETADO", fg='#FF9800')
        else:
            self.contador_faltantes.config(fg='#d32f2f')  # Rojo
            self.label_faltantes.config(text="FALTAN POR ESCANEAR:", fg='#d32f2f')
    
    def mostrar(self):
        if self.ventana.winfo_exists():
            self.ventana.deiconify()
            self.ventana.lift()
    
    def ocultar(self):
        if self.ventana.winfo_exists():
            self.ventana.withdraw()

if __name__ == "__main__":
    try:
        establecer_estado_inicial()
        
        root = tk.Tk()
        root.withdraw()
        
        control_visibilidad = ControlVisibilidad(root)
        bloqueador_pantalla = BloqueadorPantalla(root)
        
        app_bloqueo = AppBloqueo(root, cantidad=5, control_visibilidad=control_visibilidad)
        mouse_app = MouseApp(root, control_visibilidad=control_visibilidad)
        
        buscador_codigos = BuscadorCodigos(root, app_bloqueo)
        app_bloqueo.buscador_codigos = buscador_codigos
        
        ventana_blanca = VentanaBlanca(root)
        
        # CONEXIÓN BIDIRECCIONAL
        mouse_app.app_bloqueo = app_bloqueo
        app_bloqueo.mouse_app = mouse_app
        
        control_visibilidad.set_apps(app_bloqueo, mouse_app, bloqueador_pantalla, ventana_blanca)
        app_bloqueo.control_visibilidad = control_visibilidad
        
        # Inicializar contador en ventana blanca
        ventana_blanca.actualizar_contador(app_bloqueo.meta, 0)
        
        root.deiconify()
        
        def enfocar_mouse_inicio():
            try:
                mouse_app.root_mouse.lift()
                mouse_app.root_mouse.focus_force()
                mouse_app.entrada_mouse.focus()
            except Exception:
                pass
        
        root.after(1000, enfocar_mouse_inicio)
        
        root.mainloop()
        
    except Exception as e:
        print(f"Error: {e}")