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
import hashlib
import json
from datetime import datetime, timedelta
import uuid
import base64
import zlib
import hmac
# Agregar esta importación al inicio
from tkinter import simpledialog


# ========== CONFIGURACIÓN PARA .EXE ==========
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
#IMPLEMENTACION NUEVA1
# ========== SISTEMA DE PROTECCIÓN DE ARCHIVOS ==========
class ProteccionArchivos:
    def __init__(self):
        self.clave_ofuscacion = "AUDI_PROTECTION_2024_SECURE_KEY"
    
    def ofuscar_datos(self, datos):
        """Ofusca datos para hacerlos menos legibles"""
        try:
            datos_str = json.dumps(datos, sort_keys=True, separators=(',', ':'))
            # Comprimir
            comprimido = zlib.compress(datos_str.encode('utf-8'))
            # Codificar en base64
            codificado = base64.b64encode(comprimido)
            # Mezclar con clave
            mezclado = self._mezclar_con_clave(codificado)
            return base64.b64encode(mezclado).decode('ascii')
        except Exception as e:
            print(f"❌ Error ofuscando datos: {e}")
            return None
    
    def desofuscar_datos(self, datos_ofuscados):
        """Desofusca datos"""
        try:
            if not datos_ofuscados:
                return None
            # Decodificar base64
            decodificado = base64.b64decode(datos_ofuscados.encode('ascii'))
            # Desmezclar con clave
            desmezclado = self._desmezclar_con_clave(decodificado)
            # Decodificar base64 interno
            decodificado2 = base64.b64decode(desmezclado)
            # Descomprimir
            descomprimido = zlib.decompress(decodificado2)
            return json.loads(descomprimido.decode('utf-8'))
        except Exception as e:
            print(f"❌ Error desofuscando datos: {e}")
            return None
    
    def _mezclar_con_clave(self, data):
        """Mezcla datos con clave para ofuscación"""
        clave_bytes = self.clave_ofuscacion.encode('utf-8')
        resultado = bytearray()
        for i, byte in enumerate(data):
            clave_byte = clave_bytes[i % len(clave_bytes)]
            resultado.append(byte ^ clave_byte)
        return bytes(resultado)
    
    def _desmezclar_con_clave(self, data):
        """Desmezcla datos con clave"""
        return self._mezclar_con_clave(data)  # XOR es reversible

# ========== MONITOR DE INTEGRIDAD ==========
class MonitorIntegridad:
    def __init__(self):
        self.archivos_monitoreados = [
            "licencia.lic",
            "prueba.dat", 
            "integridad.chk"
        ]
        self.hashes_originales = {}
        self.cargar_hashes_originales()
    
    def cargar_hashes_originales(self):
        """Carga los hashes originales de los archivos"""
        for archivo in self.archivos_monitoreados:
            ruta = recurso_absoluto(archivo)
            if os.path.exists(ruta):
                with open(ruta, 'rb') as f:
                    self.hashes_originales[archivo] = hashlib.sha256(f.read()).hexdigest()
    
    def verificar_modificaciones(self):
        """Verifica si los archivos han sido modificados"""
        modificaciones = []
        
        for archivo in self.archivos_monitoreados:
            ruta = recurso_absoluto(archivo)
            
            if os.path.exists(ruta):
                with open(ruta, 'rb') as f:
                    hash_actual = hashlib.sha256(f.read()).hexdigest()
                
                if archivo in self.hashes_originales:
                    if hash_actual != self.hashes_originales[archivo]:
                        modificaciones.append(archivo)
                else:
                    # Archivo nuevo no registrado
                    modificaciones.append(archivo)
            else:
                # Archivo eliminado
                if archivo in self.hashes_originales:
                    modificaciones.append(archivo)
        
        return modificaciones
    
    def iniciar_monitoreo(self):
        """Inicia monitoreo periódico"""
        def monitorear():
            while True:
                modificaciones = self.verificar_modificaciones()
                if modificaciones:
                    print(f"⚠️ ALERTA: Archivos modificados: {modificaciones}")
                    # Registrar en log de seguridad
                    with open(recurso_absoluto("security.log"), "a") as f:
                        f.write(f"{datetime.now()}: Archivos modificados - {modificaciones}\n")
                time.sleep(60)  # Verificar cada minuto
        
        threading.Thread(target=monitorear, daemon=True).start()

# ========== INTERFAZ DE ACTIVACIÓN ==========
class InterfazActivacion:
    def __init__(self, parent, sistema_licencias, sistema_activacion):
        self.parent = parent
        self.sistema_licencias = sistema_licencias
        self.sistema_activacion = sistema_activacion
    
    def mostrar_ventana_activacion(self):
        """Muestra ventana para que el cliente ingrese código de activación"""
        ventana = tk.Toplevel(self.parent)
        ventana.title("Activación del Programa")
        ventana.geometry("500x450+500+300")
        ventana.resizable(False, False)
        ventana.attributes("-topmost", True)
        ventana.grab_set()
        
        frame = tk.Frame(ventana, padx=20, pady=20)
        frame.pack(fill="both", expand=True)
        
        # Título
        tk.Label(frame, text="🔑 ACTIVACIÓN REQUERIDA", 
                font=("Arial", 16, "bold"), fg="red").pack(pady=(0, 15))
        
        # Información del estado
        datos_trial = self.sistema_licencias._cargar_todos_los_datos_prueba()
        intentos = datos_trial.get("intentos_reinstalacion", 0) if datos_trial else 0
        
        tk.Label(frame, text="❌ LÍMITE DE REINSTALACIONES ALCANZADO", 
                font=("Arial", 12, "bold"), fg="red").pack(pady=5)
        
        tk.Label(frame, text=f"Reinstalaciones utilizadas: {intentos}/3", 
                font=("Arial", 11)).pack(pady=2)
        
        tk.Label(frame, text="Para continuar usando el programa, ingrese el código\nde activación proporcionado por el administrador.",
                font=("Arial", 11), justify="center").pack(pady=10)
        
        # Campo para código
        tk.Label(frame, text="Código de Activación:", font=("Arial", 11, "bold")).pack(anchor="w", pady=(15, 5))
        self.entry_codigo = tk.Entry(frame, font=("Courier", 16), width=20, justify="center")
        self.entry_codigo.pack(pady=5, fill="x")
        self.entry_codigo.focus()
        
        # Resultado
        self.label_resultado = tk.Label(frame, text="", font=("Arial", 10))
        self.label_resultado.pack(pady=5)
        
        # BOTONES MEJORADOS - CON ACCESO RÁPIDO A ADMIN
        btn_frame = tk.Frame(frame)
        btn_frame.pack(pady=15)
        
        # Fila 1 de botones
        btn_frame1 = tk.Frame(btn_frame)
        btn_frame1.pack(pady=5)
        
        # Botón principal de activación
        tk.Button(btn_frame1, text="🔓 Activar Programa", 
                 command=self.activar,
                 bg="green", fg="white",
                 font=("Arial", 12, "bold"), padx=20, pady=8, width=15).pack(side="left", padx=5)
        
        self.entry_codigo.bind("<Return>", lambda e: self.activar())
        
        # Fila 2 de botones - ACCESO RÁPIDO
        btn_frame2 = tk.Frame(btn_frame)
        btn_frame2.pack(pady=5)
        
        # BOTÓN NUEVO: ACCESO ADMINISTRADOR
        tk.Button(btn_frame2, text="🔧 Panel Administrador", 
                 command=self._acceso_panel_admin,
                 bg="#8B4513", fg="white",
                 font=("Arial", 10, "bold"), padx=15, pady=6).pack(side="left", padx=5)
        
        # Botón de contacto soporte (existente)
        tk.Button(btn_frame2, text="📞 Contactar Soporte", 
                 command=self.contactar_soporte,
                 font=("Arial", 10), padx=15, pady=6).pack(side="left", padx=5)
        
        # Información del sistema (para soporte)
        info_frame = tk.Frame(frame)
        info_frame.pack(fill="x", pady=10)
        
        info_text = f"Equipo: {os.environ.get('COMPUTERNAME', 'Desconocido')} | Hash: {self.sistema_licencias.generar_hash_sistema()[:16]}..."
        tk.Label(info_frame, text=info_text, font=("Arial", 8), fg="gray").pack()
        
        # INFORMACIÓN ADICIONAL SOBRE EL BOTÓN ADMIN
        info_admin = tk.Label(frame, 
                            text="💡 Si eres el administrador, usa el botón 'Panel Administrador' para generar códigos",
                            font=("Arial", 9), fg="blue", wraplength=400)
        info_admin.pack(pady=5)
    
    def activar(self):
        """Activa el programa con el código ingresado"""
        codigo = self.entry_codigo.get().strip()
        if not codigo:
            self.label_resultado.config(text="❌ Por favor ingrese un código de activación", fg="red")
            return
        
        resultado, mensaje = self.sistema_activacion.verificar_codigo_activacion(codigo)
        if resultado:
            self.label_resultado.config(text=f"✅ {mensaje}", fg="green")
            # Cerrar ventana después de 3 segundos
            self.entry_codigo.master.after(3000, self._reiniciar_aplicacion)
        else:
            self.label_resultado.config(text=f"❌ {mensaje}", fg="red")
            self.entry_codigo.delete(0, tk.END)
            self.entry_codigo.focus()

    def _acceso_panel_admin(self):
        """Acceso rápido al panel de administración desde la ventana de activación"""
        # Verificar contraseña de administrador
        if not self._verificar_contrasena_admin():
            return
        
        # Si la contraseña es correcta, crear y mostrar panel de administración
        # 🚨 CORRECCIÓN: Crear el panel directamente sin importar
        self._crear_panel_admin_directo()
    
    def _crear_panel_admin_directo(self):
        """Crea el panel de administración directamente sin importaciones"""
        # Crear una versión simplificada del panel de administración
        ventana_admin = tk.Toplevel()
        ventana_admin.title("🔧 Panel de Administración - Generar Códigos")
        ventana_admin.geometry("600x500+400+200")
        ventana_admin.attributes("-topmost", True)
        
        frame = tk.Frame(ventana_admin, padx=20, pady=20)
        frame.pack(fill="both", expand=True)
        
        # Título
        tk.Label(frame, text="🔧 GENERADOR DE CÓDIGOS DE ACTIVACIÓN", 
                font=("Arial", 14, "bold")).pack(pady=10)
        
        # Información del sistema
        info_text = f"""
💻 INFORMACIÓN DEL SISTEMA:
• Equipo: {os.environ.get('COMPUTERNAME', 'Desconocido')}
• Usuario: {os.environ.get('USERNAME', 'Desconocido')}
• Hash: {self.sistema_licencias.generar_hash_sistema()}
        """
        tk.Label(frame, text=info_text, font=("Consolas", 9), 
                justify="left", bg="#e8f4fd").pack(fill="x", pady=10)
        
        # Configuración del código
        config_frame = tk.Frame(frame)
        config_frame.pack(fill="x", pady=10)
        
        tk.Label(config_frame, text="Tipo de activación:", font=("Arial", 11)).grid(row=0, column=0, sticky="w", pady=5)
        self.combo_tipo = ttk.Combobox(config_frame, values=[
            "prueba_extra", "extension_30d", "extension_60d", "extension_90d"
        ], width=15)
        self.combo_tipo.set("prueba_extra")
        self.combo_tipo.grid(row=0, column=1, sticky="w", padx=10, pady=5)
        
        tk.Label(config_frame, text="Días adicionales:", font=("Arial", 11)).grid(row=1, column=0, sticky="w", pady=5)
        self.entry_dias = tk.Entry(config_frame, width=10)
        self.entry_dias.insert(0, "30")
        self.entry_dias.grid(row=1, column=1, sticky="w", padx=10, pady=5)
        
        # Botón generar
        tk.Button(frame, text="🔄 Generar Código", 
                 command=self._generar_codigo_directo,
                 bg="green", fg="white", font=("Arial", 12, "bold"),
                 padx=20, pady=10).pack(pady=20)
        
        # Área de resultado
        self.frame_resultado_admin = tk.Frame(frame, relief="solid", bd=1, bg="#f0f0f0")
        self.frame_resultado_admin.pack(fill="x", pady=10)
        self.frame_resultado_admin.pack_forget()
    
    def _generar_codigo_directo(self):
        """Genera código directamente desde el panel simplificado"""
        try:
            tipo = self.combo_tipo.get()
            dias = int(self.entry_dias.get())
            
            if dias <= 0:
                messagebox.showerror("Error", "Los días deben ser un número positivo")
                return
            
            # Generar código usando el sistema existente
            codigo, datos = self.sistema_activacion.generar_codigo_activacion(tipo, dias)
            
            # Mostrar resultado
            self._mostrar_resultado_admin(codigo, datos)
            
        except ValueError:
            messagebox.showerror("Error", "Por favor ingrese un número válido de días")
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo generar el código: {str(e)}")
    
    def _mostrar_resultado_admin(self, codigo, datos):
        """Muestra el resultado en el panel admin"""
        # Mostrar frame de resultado
        self.frame_resultado_admin.pack(fill="x", pady=10)
        
        # Limpiar contenido anterior
        for widget in self.frame_resultado_admin.winfo_children():
            widget.destroy()
        
        # Título
        tk.Label(self.frame_resultado_admin, text="✅ CÓDIGO GENERADO EXITOSAMENTE", 
                font=("Arial", 12, "bold"), bg="#f0f0f0").pack(pady=5)
        
        # Código en grande
        frame_codigo = tk.Frame(self.frame_resultado_admin, bg="#f0f0f0")
        frame_codigo.pack(fill="x", pady=5)
        
        tk.Label(frame_codigo, text="CÓDIGO:", font=("Arial", 10, "bold"), bg="#f0f0f0").pack()
        tk.Label(frame_codigo, text=codigo, font=("Courier", 16, "bold"), 
                bg="#ffffff", relief="solid", bd=1, padx=10, pady=5).pack(pady=5)
        
        # Información del código
        info_text = f"""
📋 INFORMACIÓN:
• Tipo: {datos['tipo']}
• Días: {datos['dias_extra']}
• Hash: {datos['hash_sistema'][:16]}...
• Fecha: {datos['fecha_generacion'][:19]}

💡 INSTRUCCIONES:
1. Copie este código
2. Regrese a la ventana de activación  
3. Péguelo en el campo de código
4. Haga clic en 'Activar Programa'
        """
        tk.Label(self.frame_resultado_admin, text=info_text, font=("Consolas", 9), 
                justify="left", bg="#f0f0f0").pack(fill="x", pady=5)
        
        # Botón copiar
        tk.Button(self.frame_resultado_admin, text="📋 Copiar Código", 
                 command=lambda: self._copiar_codigo(codigo),
                 bg="#2196F3", fg="white").pack(pady=10)
    
    def _copiar_codigo(self, codigo):
        """Copia el código al portapapeles"""
        try:
            import pyperclip
            pyperclip.copy(codigo)
            messagebox.showinfo("Éxito", "Código copiado al portapapeles")
        except:
            # Fallback
            self.entry_codigo.clipboard_clear()
            self.entry_codigo.clipboard_append(codigo)
            messagebox.showinfo("Éxito", "Código copiado al portapapeles")
    
    def _verificar_contrasena_admin(self):
        """Verifica la contraseña de administrador"""
        ventana_pass = tk.Toplevel()
        ventana_pass.title("Acceso Administrador")
        ventana_pass.geometry("300x150+600+400")
        ventana_pass.attributes("-topmost", True)
        ventana_pass.resizable(False, False)
        ventana_pass.grab_set()
        
        tk.Label(ventana_pass, text="Contraseña de administrador:").pack(pady=15)
        
        entry_pass = tk.Entry(ventana_pass, show="*")
        entry_pass.pack(pady=5, padx=20, fill="x")
        entry_pass.focus()
        
        resultado = [False]
        
        def verificar():
            if entry_pass.get() == "ADMIN_AUDI_2024":
                resultado[0] = True
                ventana_pass.destroy()
            else:
                messagebox.showerror("Error", "Contraseña incorrecta")
                entry_pass.delete(0, tk.END)
                entry_pass.focus()
                
        entry_pass.bind("<Return>", lambda e: verificar())
        tk.Button(ventana_pass, text="Aceptar", command=verificar).pack(pady=10)
        
        ventana_pass.wait_window()
        return resultado[0]
    
    def contactar_soporte(self):
        """Muestra información de contacto para soporte"""
        info_soporte = f"""
📞 CONTACTO DE SOPORTE TÉCNICO

Para obtener un código de activación, contacte al administrador 
con la siguiente información:

• Equipo: {os.environ.get('COMPUTERNAME', 'Desconocido')}
• Usuario: {os.environ.get('USERNAME', 'Desconocido')}
• Hash: {self.sistema_licencias.generar_hash_sistema()}
• Fecha: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}

🔧 SI ERES EL ADMINISTRADOR:
Usa el botón 'Panel Administrador' para generar códigos

El administrador generará un código específico para este equipo.
"""
        messagebox.showinfo("Información de Soporte", info_soporte)
    
    def _reiniciar_aplicacion(self):
        """Reinicia la aplicación después de la activación"""
        messagebox.showinfo("Reinicio Requerido", 
                          "El programa se reiniciará para aplicar los cambios.\n\n"
                          "Por favor, ejecútelo nuevamente.")
        os._exit(0)
# ========== SISTEMA DE ACTIVACIÓN ==========
class SistemaActivacion:
    def __init__(self, sistema_licencias):
        self.archivo_activacion = recurso_absoluto("activacion.key")
        self.clave_activacion = "AUDI_ACTIVATION_2024_SECRET"
        self.sistema_licencias = sistema_licencias
        
    def generar_codigo_activacion(self, tipo="prueba_extra", dias=30):
        """Genera un código de activación para el cliente"""
        datos_activacion = {
            "tipo": tipo,
            "dias_extra": dias,
            "fecha_generacion": datetime.now().isoformat(),
            "hash_sistema": self.sistema_licencias.generar_hash_sistema(),
            "codigo_id": str(uuid.uuid4()),
            "usos_permitidos": 1
        }
        
        # Crear código único
        codigo_bruto = f"{tipo}_{dias}_{datos_activacion['codigo_id']}"
        codigo_activacion = hashlib.sha256(
            f"{codigo_bruto}{self.clave_activacion}".encode()
        ).hexdigest()[:16].upper()
        
        datos_activacion["codigo"] = codigo_activacion
        
        # Guardar código
        with open(self.archivo_activacion, "w") as f:
            json.dump(datos_activacion, f, indent=2)
        
        return codigo_activacion, datos_activacion
    
    def verificar_codigo_activacion(self, codigo_ingresado):
        """Verifica y aplica un código de activación"""
        try:
            if not os.path.exists(self.archivo_activacion):
                return False, "No hay códigos de activación generados"
            
            with open(self.archivo_activacion, "r") as f:
                datos_activacion = json.load(f)
            
            # Verificar código
            if datos_activacion.get("codigo") != codigo_ingresado.upper():
                return False, "Código de activación inválido"
            
            # Verificar usos
            if datos_activacion.get("usos_permitidos", 0) <= 0:
                return False, "Este código ya fue utilizado"
            
            # Verificar hash del sistema
            hash_actual = self.sistema_licencias.generar_hash_sistema()
            if datos_activacion.get("hash_sistema") != hash_actual:
                return False, "Este código no es para este equipo"
            
            # Aplicar activación
            return self._aplicar_activacion(datos_activacion)
            
        except Exception as e:
            return False, f"Error verificando código: {str(e)}"
    
    def _aplicar_activacion(self, datos_activacion):
        """Aplica la activación al sistema"""
        try:
            # Cargar datos actuales de prueba
            datos_trial = self.sistema_licencias._cargar_todos_los_datos_prueba()
            
            if not datos_trial:
                return False, "No se encontraron datos de prueba existentes"
            
            # Resetear contador de reinstalaciones
            datos_trial["intentos_reinstalacion"] = 0
            datos_trial["activaciones_extra"] = datos_trial.get("activaciones_extra", 0) + 1
            datos_trial["ultima_activacion"] = datetime.now().isoformat()
            
            # Extender período si es necesario
            dias_extra = datos_activacion.get("dias_extra", 30)
            if datos_activacion.get("tipo") == "prueba_extra":
                # Crear nueva fecha de primera instalación (extender el período)
                nueva_fecha = datetime.now() - timedelta(days=(30 - dias_extra))
                datos_trial["primera_instalacion"] = nueva_fecha.isoformat()
            
            # Guardar datos actualizados
            self.sistema_licencias._guardar_todos_los_datos_prueba(datos_trial)
            
            # Marcar código como usado
            datos_activacion["usos_permitidos"] = 0
            datos_activacion["fecha_uso"] = datetime.now().isoformat()
            with open(self.archivo_activacion, "w") as f:
                json.dump(datos_activacion, f, indent=2)
            
            return True, f"✅ Activación aplicada exitosamente.\n\nAhora tienes {dias_extra} días de prueba y reinstalaciones disponibles."
            
        except Exception as e:
            return False, f"Error aplicando activación: {str(e)}"

# ========== SISTEMA DE LICENCIAS MEJORADO ==========
class SistemaLicenciasMejorado:
    def __init__(self):
        self.archivo_licencia = recurso_absoluto("licencia.lic")
        self.archivo_prueba = recurso_absoluto("prueba.dat")
        self.archivo_integridad = recurso_absoluto("integridad.chk")
        self.clave_maestra = "CLAVE_SECRETA_MUY_SEGURA_2024_AUDI_PRO"
        self.proteccion = ProteccionArchivos()
        self.monitor = MonitorIntegridad()
        self.sistema_activacion = None  # Se establecerá después
        self.interfaz_activacion = None  # Se establecerá después
        
    def set_sistema_activacion(self, sistema_activacion):
        """Establece el sistema de activación (para evitar dependencia circular)"""
        self.sistema_activacion = sistema_activacion
        
    def set_interfaz_activacion(self, interfaz_activacion):
        """Establece la interfaz de activación (para evitar dependencia circular)"""
        self.interfaz_activacion = interfaz_activacion
        
    def generar_hash_seguro(self, datos):
        """Genera un hash HMAC más seguro"""
        datos_str = json.dumps(datos, sort_keys=True, separators=(',', ':'))
        return hmac.new(
            self.clave_maestra.encode('utf-8'), 
            datos_str.encode('utf-8'), 
            hashlib.sha512
        ).hexdigest()
    
    def verificar_integridad(self, datos, firma_proporcionada):
        """Verifica que los datos no han sido modificados"""
        firma_calculada = self.generar_hash_seguro(datos)
        return hmac.compare_digest(firma_calculada, firma_proporcionada)
    
    def generar_hash_sistema(self):
        """Genera un hash único basado en características del sistema"""
        try:
            info_sistema = {
                "nombre_pc": os.environ.get('COMPUTERNAME', ''),
                "usuario": os.environ.get('USERNAME', ''),
                "directorio_base": os.path.abspath("."),
                "fecha_instalacion": datetime.now().strftime("%Y%m%d"),
            }
            
            datos_hash = json.dumps(info_sistema, sort_keys=True)
            hash_final = hashlib.sha256(datos_hash.encode('utf-8')).hexdigest()
            
            print(f"🔐 HASH SISTEMA GENERADO: {hash_final[:16]}...")
            return hash_final
            
        except Exception as e:
            print(f"⚠️ Error generando hash sistema: {e}")
            return hashlib.sha256("fallback_system_hash".encode()).hexdigest()

    def _usar_registro_windows(self):
        """Usa el registro de Windows para almacenar datos de prueba"""
        try:
            if os.name == 'nt':
                import winreg
                
                clave_registro = r"SOFTWARE\AudiScanner"
                nombre_valor = "TrialData"
                
                # Intentar leer del registro
                try:
                    clave = winreg.OpenKey(winreg.HKEY_CURRENT_USER, clave_registro)
                    valor, _ = winreg.QueryValueEx(clave, nombre_valor)
                    winreg.CloseKey(clave)
                    
                    # Desofuscar datos
                    datos = self.proteccion.desofuscar_datos(valor)
                    if datos and "fecha_instalacion" in datos:
                        return datos
                        
                except WindowsError:
                    # No existe en registro, crear nuevo
                    pass
                
                # Crear nueva entrada
                hash_sistema = self.generar_hash_sistema()
                datos_prueba = {
                    "fecha_instalacion": datetime.now().isoformat(),
                    "hash_sistema": hash_sistema,
                    "primera_instalacion": datetime.now().isoformat(),
                    "intentos_reinstalacion": 0
                }
                
                # Guardar en registro
                datos_ofuscados = self.proteccion.ofuscar_datos(datos_prueba)
                clave = winreg.CreateKey(winreg.HKEY_CURRENT_USER, clave_registro)
                winreg.SetValueEx(clave, nombre_valor, 0, winreg.REG_SZ, datos_ofuscados)
                winreg.CloseKey(clave)
                
                return datos_prueba
                
        except Exception as e:
            print(f"⚠️ Error con registro Windows: {e}")
        
        return None

    def _obtener_ruta_appdata(self):
        """Obtiene ruta en AppData oculto"""
        if os.name == 'nt':
            appdata = os.environ.get('APPDATA', '')
            if appdata:
                return os.path.join(appdata, "Microsoft", "AudiScan", "trial.ms")
        return recurso_absoluto(".trial_hidden")

    def _cargar_datos_prueba(self, ruta):
        """Carga datos de prueba"""
        try:
            if os.path.exists(ruta):
                with open(ruta, "r", encoding="utf-8") as f:
                    contenido = f.read().strip()
                
                if contenido:
                    return self.proteccion.desofuscar_datos(contenido)
        except:
            pass
        return None

    def _guardar_datos_prueba(self, datos, ruta):
        """Guarda datos de prueba de forma segura"""
        try:
            # Crear directorio si no existe
            os.makedirs(os.path.dirname(ruta), exist_ok=True)
            
            # Ofuscar datos
            datos_ofuscados = self.proteccion.ofuscar_datos(datos)
            
            with open(ruta, "w", encoding="utf-8") as f:
                f.write(datos_ofuscados)
                
            # Ocultar archivo en Windows
            if os.name == 'nt' and ("hidden" in ruta.lower() or "appdata" in ruta.lower()):
                try:
                    import ctypes
                    FILE_ATTRIBUTE_HIDDEN = 0x02
                    ctypes.windll.kernel32.SetFileAttributesW(ruta, FILE_ATTRIBUTE_HIDDEN)
                except:
                    pass
                    
        except Exception as e:
            print(f"⚠️ Error guardando {ruta}: {e}")

    def _cargar_todos_los_datos_prueba(self):
        """Intenta cargar datos de todas las ubicaciones"""
        ubicaciones = [
            self._usar_registro_windows(),  # Prioridad: registro Windows
            self._cargar_datos_prueba(recurso_absoluto("prueba.dat")),
            self._cargar_datos_prueba(recurso_absoluto(".prueba_hidden")),
            self._cargar_datos_prueba(self._obtener_ruta_appdata())
        ]
        
        for datos in ubicaciones:
            if datos:
                return datos
        
        return None

    def _guardar_todos_los_datos_prueba(self, datos):
        """Guarda datos en todas las ubicaciones"""
        # Registro de Windows
        self._guardar_en_registro_windows(datos)
        
        # Archivos locales
        ubicaciones_archivo = [
            recurso_absoluto("prueba.dat"),
            recurso_absoluto(".prueba_hidden"), 
            self._obtener_ruta_appdata()
        ]
        
        for ubicacion in ubicaciones_archivo:
            self._guardar_datos_prueba(datos, ubicacion)

    def _guardar_en_registro_windows(self, datos):
        """Guarda datos en registro de Windows"""
        try:
            if os.name == 'nt':
                import winreg
                
                clave_registro = r"SOFTWARE\AudiScanner"
                nombre_valor = "TrialData"
                
                datos_ofuscados = self.proteccion.ofuscar_datos(datos)
                clave = winreg.CreateKey(winreg.HKEY_CURRENT_USER, clave_registro)
                winreg.SetValueEx(clave, nombre_valor, 0, winreg.REG_SZ, datos_ofuscados)
                winreg.CloseKey(clave)
                
        except Exception as e:
            print(f"⚠️ Error guardando en registro: {e}")

    def _detectar_manipulacion_trial(self, datos_trial):
        """Detecta si el usuario está manipulando el sistema de prueba"""
        alertas = []
        
        try:
            # 1. Verificar consistencia de fechas
            fecha_instalacion = datetime.fromisoformat(datos_trial.get("fecha_instalacion", ""))
            fecha_primera = datetime.fromisoformat(datos_trial.get("primera_instalacion", ""))
            
            if fecha_instalacion < fecha_primera:
                alertas.append("FECHA_INSTALACION_ANTERIOR")
            
            # 2. Verificar hash del sistema
            hash_actual = self.generar_hash_sistema()
            hash_guardado = datos_trial.get("hash_sistema", "")
            
            if hash_actual != hash_guardado:
                alertas.append("HASH_SISTEMA_MODIFICADO")
            
            # 3. Verificar número de reinstalaciones
            intentos = datos_trial.get("intentos_reinstalacion", 0)
            if intentos > 5:
                alertas.append("REINSTALACIONES_EXCESIVAS")
            
            # 4. Verificar tiempo entre reinstalaciones
            if "ultimo_intento" in datos_trial:
                ultimo_intento = datetime.fromisoformat(datos_trial["ultimo_intento"])
                tiempo_desde_ultimo = (datetime.now() - ultimo_intento).total_seconds()
                
                if tiempo_desde_ultimo < 300:  # 5 minutos
                    alertas.append("REINSTALACIONES_SOSPECHOSAS")
        
        except Exception as e:
            alertas.append(f"ERROR_VERIFICACION: {str(e)}")
        
        return alertas

    def _mostrar_interfaz_activacion(self, datos_trial):
        """Muestra la interfaz de activación cuando se alcanza el límite"""
        print("🔓 MOSTRANDO INTERFAZ DE ACTIVACIÓN...")
        
        # Crear ventana temporal para la interfaz de activación
        root_activacion = tk.Tk()
        root_activacion.withdraw()  # Ocultar ventana principal temporal
        
        # Mostrar mensaje informativo primero
        messagebox.showwarning(
            "Activación Requerida", 
            "Se ha alcanzado el límite de reinstalaciones.\n\n"
            "Se abrirá la ventana de activación para que ingrese\n"
            "el código proporcionado por el administrador."
        )
        
        # Mostrar interfaz de activación
        if self.interfaz_activacion:
            self.interfaz_activacion.mostrar_ventana_activacion()
        else:
            # Crear interfaz temporal si no está configurada
            interfaz_temp = InterfazActivacion(root_activacion, self, self.sistema_activacion)
            interfaz_temp.mostrar_ventana_activacion()
        
        # Ejecutar el loop de la interfaz
        root_activacion.mainloop()

    def _modo_prueba_ultra_seguro(self):
        """Implementación final segura contra borrado/reinstalación"""
        try:
            # 1. Cargar datos existentes de CUALQUIER ubicación
            datos_trial = self._cargar_todos_los_datos_prueba()
            
            if datos_trial:
                # 2. Detectar manipulación
                alertas = self._detectar_manipulacion_trial(datos_trial)
                
                if alertas:
                    print(f"⚠️ ALERTAS DE SEGURIDAD: {alertas}")
                    with open(recurso_absoluto("security.log"), "a") as f:
                        f.write(f"{datetime.now()}: {alertas}\n")
                
                # 3. Verificar fecha de PRIMERA instalación (INMUTABLE)
                fecha_primera = datetime.fromisoformat(datos_trial["primera_instalacion"])
                dias_desde_primera = (datetime.now() - fecha_primera).days
                
                if dias_desde_primera > 30:
                    return False, "Período de prueba finalizado (30 días desde la primera instalación)"
                
                # 4. Verificar límite de reinstalaciones
                intentos = datos_trial.get("intentos_reinstalacion", 0)
                if intentos >= 3:
                    # ✅ MOSTRAR INTERFAZ DE ACTIVACIÓN (BLOQUEANTE)
                    self._mostrar_interfaz_activacion(datos_trial)
                    # Después de que el usuario cierre la interfaz, verificar nuevamente
                    datos_trial_actualizado = self._cargar_todos_los_datos_prueba()
                    if datos_trial_actualizado and datos_trial_actualizado.get("intentos_reinstalacion", 0) < 3:
                        # El usuario activó correctamente, continuar
                        intentos = datos_trial_actualizado.get("intentos_reinstalacion", 0)
                        dias_desde_primera = (datetime.now() - datetime.fromisoformat(datos_trial_actualizado["primera_instalacion"])).days
                        dias_restantes = 30 - dias_desde_primera
                        return True, f"Modo prueba reactivado - {dias_restantes} días restantes"
                    else:
                        # El usuario no activó o la activación falló
                        return False, "Límite de reinstalaciones alcanzado. Se requiere activación."
                
                # 5. Actualizar datos actuales (si no llegó al límite)
                datos_trial["fecha_instalacion"] = datetime.now().isoformat()
                datos_trial["intentos_reinstalacion"] = intentos + 1
                datos_trial["ultimo_intento"] = datetime.now().isoformat()
                
                # 6. Guardar datos actualizados
                self._guardar_todos_los_datos_prueba(datos_trial)
                
                dias_restantes = 30 - dias_desde_primera
                return True, f"Modo prueba - {dias_restantes} días restantes (Reinstalación #{intentos + 1})"
            
            else:
                # ✅ PRIMERA INSTALACIÓN
                datos_nuevos = {
                    "fecha_instalacion": datetime.now().isoformat(),
                    "primera_instalacion": datetime.now().isoformat(),
                    "hash_sistema": self.generar_hash_sistema(),
                    "intentos_reinstalacion": 1,
                    "instalacion_id": str(uuid.uuid4()),
                    "equipo": os.environ.get('COMPUTERNAME', 'Desconocido'),
                    "usuario": os.environ.get('USERNAME', 'Desconocido')
                }
                
                self._guardar_todos_los_datos_prueba(datos_nuevos)
                return True, "Modo prueba activado - 30 días disponibles"
                
        except Exception as e:
            return False, f"Error en modo prueba: {str(e)}"

    def generar_licencia_protegida(self, dias_validez=365):
        """Genera licencia con múltiples protecciones"""
        try:
            datos_licencia = {
                "fecha_emision": datetime.now().isoformat(),
                "fecha_expiracion": (datetime.now() + timedelta(days=dias_validez)).isoformat(),
                "tipo": "comercial",
                "estado": "activa",
                "version": "2.0",
                "hash_sistema": self.generar_hash_sistema(),
                "nombre_equipo": os.environ.get('COMPUTERNAME', 'Desconocido'),
                "usuario_equipo": os.environ.get('USERNAME', 'Desconocido'),
                "fecha_vinculacion": datetime.now().isoformat(),
                "max_transferencias": 1
            }
            
            # Crear firma digital
            firma = self.generar_hash_seguro(datos_licencia)
            
            # Paquete completo
            licencia_completa = {
                "version": "2.0",
                "datos": datos_licencia,
                "firma": firma,
                "fecha_generacion": datetime.now().isoformat()
            }
            
            # Ofuscar licencia
            licencia_ofuscada = self.proteccion.ofuscar_datos(licencia_completa)
            
            if not licencia_ofuscada:
                return None
            
            # Guardar con formato especial
            with open(self.archivo_licencia, "w", encoding="utf-8") as f:
                f.write("# AUDI LICENSE FILE v2.0\n")
                f.write("# DO NOT MODIFY THIS FILE\n")
                f.write(licencia_ofuscada)
            
            # Crear archivo de integridad
            self.crear_archivo_integridad()
            
            messagebox.showinfo("Licencia Generada", 
                              f"✅ Licencia protegida generada\n"
                              f"📅 Válida por {dias_validez} días\n"
                              f"🔒 Múltiples protecciones activas\n"
                              f"📍 Vinculada a: {datos_licencia['nombre_equipo']}")
            
            return licencia_completa
            
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo generar la licencia: {str(e)}")
            return None

    def crear_archivo_integridad(self):
        """Crea archivo de verificación de integridad"""
        try:
            datos_integridad = {
                "ultima_verificacion": datetime.now().isoformat(),
                "estado": "activo",
                "hash_archivos": self.calcular_hash_archivos()
            }
            
            with open(self.archivo_integridad, "w") as f:
                json.dump(datos_integridad, f, indent=2)
        except Exception as e:
            print(f"⚠️ Error creando archivo integridad: {e}")

    def calcular_hash_archivos(self):
        """Calcula hash de los archivos críticos"""
        archivos = [self.archivo_licencia, self.archivo_prueba]
        hashes = {}
        
        for archivo in archivos:
            if os.path.exists(archivo):
                with open(archivo, 'rb') as f:
                    hashes[os.path.basename(archivo)] = hashlib.sha256(f.read()).hexdigest()
        
        return hashes

    def verificar_vinculacion_sistema(self, licencia):
        """Verifica que la licencia esté vinculada al sistema actual"""
        try:
            # Obtener hash del sistema ACTUAL
            hash_sistema_actual = self.generar_hash_sistema()
            
            # Obtener hash del sistema guardado en la licencia
            hash_sistema_licencia = licencia["datos"].get("hash_sistema", "")
            
            print(f"🔍 VERIFICANDO VINCULACIÓN:")
            print(f"   Sistema actual: {hash_sistema_actual[:16]}...")
            print(f"   Sistema licencia: {hash_sistema_licencia[:16]}...")
            
            if not hash_sistema_licencia:
                print("⚠️ Licencia no vinculada a sistema específico")
                return True, "Licencia no vinculada"
            
            # Verificar coincidencia
            if hash_sistema_actual == hash_sistema_licencia:
                print("✅ VINCULACIÓN CORRECTA - Mismo sistema")
                return True, "Vinculación verificada"
            else:
                print("❌ VINCULACIÓN FALLIDA - Sistema diferente")
                
                # Información detallada del error
                info_licencia = licencia["datos"]
                equipo_licencia = info_licencia.get("nombre_equipo", "Desconocido")
                usuario_licencia = info_licencia.get("usuario_equipo", "Desconocido")
                equipo_actual = os.environ.get('COMPUTERNAME', 'Desconocido')
                usuario_actual = os.environ.get('USERNAME', 'Desconocido')
                
                mensaje_error = f"""
🚫 ERROR DE VINCULACIÓN DE LICENCIA

Esta licencia está vinculada a otro equipo:

📋 LICENCIA ORIGINAL:
   • Equipo: {equipo_licencia}
   • Usuario: {usuario_licencia}
   • Fecha vinculación: {info_licencia.get('fecha_vinculacion', 'Desconocida')}

💻 EQUIPO ACTUAL:
   • Equipo: {equipo_actual}
   • Usuario: {usuario_actual}

⚠️ La licencia no puede ser transferida entre equipos.
Contacte al administrador para más información.
"""
                return False, mensaje_error
                
        except Exception as e:
            print(f"❌ Error verificando vinculación: {e}")
            return False, f"Error en verificación de sistema: {str(e)}"

    def verificar_licencia_completa(self):
        """Verificación completa con múltiples protecciones"""
        # 1. Verificar si existe licencia
        if not os.path.exists(self.archivo_licencia):
            return self._modo_prueba_ultra_seguro()
        
        try:
            # 2. Leer y desofuscar licencia
            with open(self.archivo_licencia, "r", encoding="utf-8") as f:
                lineas = f.readlines()
            
            # Buscar datos ofuscados (última línea)
            datos_ofuscados = lineas[-1].strip() if lineas else ""
            
            if not datos_ofuscados or datos_ofuscados.startswith('#'):
                return False, "Formato de licencia inválido"
            
            licencia = self.proteccion.desofuscar_datos(datos_ofuscados)
            
            if not licencia:
                return False, "Licencia corrupta o modificada"
            
            # 3. Verificar firma digital
            if not self.verificar_integridad(licencia["datos"], licencia["firma"]):
                return False, "Firma digital inválida - Licencia modificada"
            
            # 4. Verificar fechas
            expiracion = datetime.fromisoformat(licencia["datos"]["fecha_expiracion"])
            if datetime.now() > expiracion:
                return False, "Licencia expirada"
            
            # 5. Verificar estado
            if licencia["datos"]["estado"] != "activa":
                return False, "Licencia desactivada"
            
            # 6. ✅ VERIFICAR VINCULACIÓN AL SISTEMA
            vinculacion_ok, mensaje_vinculacion = self.verificar_vinculacion_sistema(licencia)
            if not vinculacion_ok:
                return False, mensaje_vinculacion
            
            # 7. Calcular días restantes
            dias_restantes = (expiracion - datetime.now()).days
            
            # Información detallada
            info_equipo = licencia["datos"].get("nombre_equipo", "Desconocido")
            
            return True, f"Licencia válida - {dias_restantes} días - Equipo: {info_equipo}"
            
        except Exception as e:
            return False, f"Error verificando licencia: {str(e)}"

    def mostrar_ventana_licencia(self):
        """Muestra ventana de información de licencia"""
        ventana = tk.Toplevel()
        ventana.title("Información de Licencia")
        ventana.geometry("500x400+500+300")
        ventana.resizable(False, False)
        ventana.attributes("-topmost", True)
        
        frame = tk.Frame(ventana, padx=20, pady=20)
        frame.pack(fill="both", expand=True)
        
        tk.Label(frame, text="🔐 INFORMACIÓN DE LICENCIA", 
                font=("Arial", 14, "bold")).pack(pady=(0, 20))
        
        estado, mensaje = self.verificar_licencia_completa()
        
        color = "green" if estado else "red"
        tk.Label(frame, text=f"Estado: {mensaje}", 
                font=("Arial", 12), fg=color).pack(pady=10)
        
        # Información adicional del sistema
        info_frame = tk.Frame(frame)
        info_frame.pack(fill="x", pady=10)
        
        tk.Label(info_frame, text=f"Equipo: {os.environ.get('COMPUTERNAME', 'Desconocido')}", 
                font=("Arial", 10)).pack(anchor="w")
        tk.Label(info_frame, text=f"Usuario: {os.environ.get('USERNAME', 'Desconocido')}", 
                font=("Arial", 10)).pack(anchor="w")
        tk.Label(info_frame, text=f"Hash Sistema: {self.generar_hash_sistema()[:16]}...", 
                font=("Arial", 10)).pack(anchor="w")
        
        # Botones
        btn_frame = tk.Frame(frame)
        btn_frame.pack(pady=20)
        
        tk.Button(btn_frame, text="🔑 Generar Licencia", 
                 command=self.solicitar_generar_licencia,
                 bg="blue", fg="white", font=("Arial", 10)).pack(pady=5)
        
        tk.Button(btn_frame, text="🔄 Reiniciar Prueba (Admin)", 
                 command=self.limpiar_modo_prueba_admin,
                 bg="orange", fg="white", font=("Arial", 10)).pack(pady=5)
        
        tk.Button(frame, text="Cerrar", 
                 command=ventana.destroy).pack(pady=10)
    
    def solicitar_generar_licencia(self):
        """Solicita contraseña para generar licencia"""
        ventana_pass = tk.Toplevel()
        ventana_pass.title("Contraseña de Desarrollador")
        ventana_pass.geometry("300x150+600+400")
        ventana_pass.attributes("-topmost", True)
        ventana_pass.resizable(False, False)
        ventana_pass.grab_set()
        
        tk.Label(ventana_pass, text="Contraseña de desarrollador:").pack(pady=15)
        
        entry_pass = tk.Entry(ventana_pass, show="*")
        entry_pass.pack(pady=5, padx=20, fill="x")
        entry_pass.focus()
        
        def verificar():
            if entry_pass.get() == "DESARROLLO_AUDI_2024_SEGURIDAD_MAXIMA":
                ventana_pass.destroy()
                self.generar_licencia_protegida(365)
            else:
                messagebox.showerror("Error", "Contraseña incorrecta")
                entry_pass.delete(0, tk.END)
                entry_pass.focus()
                
        entry_pass.bind("<Return>", lambda e: verificar())
        tk.Button(ventana_pass, text="Aceptar", command=verificar).pack(pady=10)

    def limpiar_modo_prueba_admin(self):
        """Limpia COMPLETAMENTE el modo prueba (solo administrador)"""
        ventana_pass = tk.Toplevel()
        ventana_pass.title("Autorización Requerida")
        ventana_pass.geometry("300x150+600+400")
        ventana_pass.attributes("-topmost", True)
        ventana_pass.resizable(False, False)
        ventana_pass.grab_set()
        
        tk.Label(ventana_pass, text="Contraseña de administrador:").pack(pady=15)
        
        entry_pass = tk.Entry(ventana_pass, show="*")
        entry_pass.pack(pady=5, padx=20, fill="x")
        entry_pass.focus()
        
        def verificar():
            if entry_pass.get() == "DESARROLLO_AUDI_2024_SEGURIDAD_MAXIMA":
                ventana_pass.destroy()
                self._ejecutar_limpieza_completa()
            else:
                messagebox.showerror("Error", "Contraseña incorrecta")
                entry_pass.delete(0, tk.END)
                entry_pass.focus()
                
        entry_pass.bind("<Return>", lambda e: verificar())
        tk.Button(ventana_pass, text="Aceptar", command=verificar).pack(pady=10)

    def _ejecutar_limpieza_completa(self):
        """Ejecuta la limpieza completa del modo prueba"""
        try:
            # Eliminar de registro Windows
            if os.name == 'nt':
                import winreg
                try:
                    winreg.DeleteKey(winreg.HKEY_CURRENT_USER, r"SOFTWARE\AudiScanner")
                    print("✅ Registro Windows limpiado")
                except WindowsError:
                    print("ℹ️ No había registro Windows que limpiar")
            
            # Eliminar archivos locales
            archivos_a_eliminar = [
                recurso_absoluto("prueba.dat"),
                recurso_absoluto(".prueba_hidden"),
                self._obtener_ruta_appdata(),
                recurso_absoluto("security.log"),
                recurso_absoluto("activacion.key")
            ]
            
            for archivo in archivos_a_eliminar:
                try:
                    if os.path.exists(archivo):
                        os.remove(archivo)
                        print(f"✅ Eliminado: {os.path.basename(archivo)}")
                except Exception as e:
                    print(f"⚠️ Error eliminando {archivo}: {e}")
            
            messagebox.showinfo("Éxito", "Modo prueba reiniciado completamente.\nAhora puede activar un nuevo período de prueba de 30 días.")
            
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo limpiar el modo prueba: {str(e)}")

# ========== VERIFICACIÓN DE LICENCIA ==========
def verificar_licencia_al_iniciar(sistema_licencias):
    """Verifica la licencia al iniciar el programa - VERSIÓN MEJORADA"""
    print("🔐 INICIANDO VERIFICACIÓN DE LICENCIA...")
    
    estado, mensaje = sistema_licencias.verificar_licencia_completa()
    
    if not estado:
        # Verificar si es un error de activación
        if "Se requiere activación" in mensaje or "Límite de reinstalaciones" in mensaje:
            print("🔓 DETECTADO LÍMITE DE REINSTALACIONES")
            # La interfaz de activación se mostrará automáticamente desde _modo_prueba_ultra_seguro
            # En este caso, permitimos que el programa continúe para mostrar la interfaz
            return True
        else:
            # Error fatal - mostrar y salir
            root = tk.Tk()
            root.withdraw()
            messagebox.showerror(
                "Error de Licencia", 
                f"❌ {mensaje}\n\nEl programa no puede continuar."
            )
            os._exit(1)
    
    print(f"✅ {mensaje}")
    
    # Iniciar monitoreo en segundo plano
    sistema_licencias.monitor.iniciar_monitoreo()
    return True

#FUNCION DE LICENCIA 1 FINAL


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


# ---------- CONFIGURACIÓN ----------
CONTRASENA_CORRECTA = "admin123"
ARCHIVO_CODIGOS = "codigos_escaneados.csv"
ARCHIVO_OCULTO = "codigos_backup_hidden.db"
ARCHIVO_SESION = "sesion_guardada.db"
ARCHIVO_ESCANEOS = "escaneos_continuos.xlsx"
MAX_REGISTROS_CSV = 1000
MAX_REGISTROS_EXCEL = 500

# ---------- CLASE LETRERO TEMPORAL ----------
class LetreroTemporal:
    def __init__(self, parent):
        self.parent = parent
        self.ventana = None
        self.progress = None
        self.activo = False
        self.cola_mensajes = []
        self.procesando = False
        
    def mostrar_letrero(self, mensaje, duracion=3000):
        """Muestra un letrero de forma secuencial"""
        print(f"📝 AGREGANDO A COLA: '{mensaje}' ({duracion}ms)")
        
        # Agregar a la cola
        self.cola_mensajes.append({
            'mensaje': mensaje,
            'duracion': duracion
        })
        
        # Si no se está procesando, iniciar la secuencia
        if not self.procesando:
            self._procesar_siguiente()
        
        return self
    
    def _procesar_siguiente(self):
        """Procesa el siguiente mensaje en la cola"""
        if not self.cola_mensajes or self.procesando:
            return
            
        self.procesando = True
        item = self.cola_mensajes.pop(0)
        
        print(f"🎬 PROCESANDO LETRERO: '{item['mensaje']}'")
        
        # Cerrar letrero anterior si existe
        self._cerrar_letrero_actual()
        
        # Crear nueva ventana de letrero
        self.ventana = tk.Toplevel(self.parent)
        self.ventana.title("Procesando...")
        
        # Hacer la ventana semi-transparente y siempre visible
        self.ventana.attributes("-topmost", True)
        self.ventana.attributes("-alpha", 0.95)
        self.ventana.overrideredirect(True)
        self.ventana.configure(bg='#2c3e50', bd=2, relief=tk.RAISED)
        
        # Centrar en la pantalla
        ancho = 600
        alto = 300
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
            text=item['mensaje'],
            font=("Segoe UI", 14, "bold"),
            bg='#2c3e50', 
            fg='#ecf0f1',
            wraplength=500,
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
        
        self.activo = True
        print(f"✅ LETRERO ACTIVO: '{item['mensaje']}'")
        
        # Programar cierre y siguiente mensaje
        duracion_real = item['duracion']
        self.ventana.after(duracion_real, self._letrero_completado)
    
    def _letrero_completado(self):
        """Se llama cuando un letrero ha completado su tiempo"""
        print("✅ LETRERO COMPLETADO, cerrando...")
        self._cerrar_letrero_actual()
        self.procesando = False
        
        # Procesar siguiente mensaje después de un pequeño delay
        self.parent.after(100, self._procesar_siguiente)
    
    def _cerrar_letrero_actual(self):
        """Cierra el letrero actual de manera segura"""
        if self.activo and self.ventana and self.ventana.winfo_exists():
            if self.progress:
                self.progress.stop()
                self.progress = None
            
            self.ventana.destroy()
            self.ventana = None
            self.activo = False
    
    def cerrar_letrero(self):
        """Cierra todos los letreros y limpia la cola"""
        self.cola_mensajes.clear()
        self._cerrar_letrero_actual()
        self.procesando = False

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
        #self.letrero_temporal = None
        self.inicializar_datos()
        self.crear_ventana_mouse(parent)
        self.letrero_temporal = None  # Instancia específica para MouseApp
    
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
        

        etiqueta = ttk.Label(self.root_mouse, text="🔍 Escanea el Número de parte a Trabajar", font=("Segoe UI", 30))
        etiqueta.pack(pady=100)

        self.entrada_mouse = ttk.Entry(self.root_mouse, font=("Consolas", 30))
        self.entrada_mouse.pack(ipady=5, padx=20, fill="x")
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
            
            if score > 90:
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
        letrero_instance = self.mostrar_letrero_mouse("🔍 BUSCANDO PARTE FIJA EN BASE DE DATOS...")  # ← Instancia
        
        # ✅ OCULTAR VENTANA PEQUEÑA AL COMENZAR LA BÚSQUEDA
        self.ocultar_ventana_pequena()
        
        # Buscar en la base de datos
        numero = self.buscar_por_parte_fija(parte_fija)
        
        # Cerrar letrero de búsqueda - CORREGIDO
        if letrero_instance:
            letrero_instance.cerrar_letrero()  # ← Ahora sí tiene el método
        
        if numero is not None:
            print(f"🎯 Número encontrado para parte fija: Fila {numero}")
            
            # Enviar a NiceLabel
            ok = self.enviar_a_nicelabel(numero)
            if ok:
                self.resultado_mouse.config(text=f"✅ Etiqueta cargada: Fila", foreground="green")
                
                # Cambiar estado
                with open(recurso_absoluto("estado_bloqueo.txt"), "w", encoding="utf-8") as f:
                    f.write("IMPRESION_ACTIVA")
                
                self.enfocar_ventana_bloqueo()
                
                return True
            else:
                self.resultado_mouse.config(text="❌ No se pudo cargar la etiqueta", foreground="red")
                self.mostrar_ventana_pequena()
                return False
        else:
            print(f"❌ No se encontró la parte fija en la base de datos: {parte_fija}")
            self.resultado_mouse.config(text="❌ Parte fija no encontrada en BD", foreground="red")
            self.mostrar_ventana_pequena()
            return False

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
            
            # Mostrar letrero durante el procesamiento
            letrero_instance = self.mostrar_letrero_mouse("🔍 PROCESANDO CÓDIGO ESCANEADO...")  # ← Ahora es una instancia
            
            # ✅ OCULTAR VENTANA PEQUEÑA AL COMENZAR A PROCESAR
            self.ocultar_ventana_pequena()
            
            codigo_limpio = self.limpiar_codigo(codigo)
            codigo_formateado = self.formatear_codigo(codigo_limpio)
            print(f"🔄 Código limpiado: '{codigo_limpio}', formateado: '{codigo_formateado}'")
            
            # VERIFICACIÓN DE DEBUG
            self.verificar_posiciones(codigo_formateado)
            
            numero = self.buscar_mejor_codigo(codigo_formateado)
            
            # Cerrar letrero de procesamiento - CORREGIDO
            if letrero_instance:
                letrero_instance.cerrar_letrero()  # ← Ahora sí tiene el método cerrar_letrero

            if numero is not None:
                print(f"🎯 Número final enviado a NiceLabel: {numero}")
                ok = self.enviar_a_nicelabel(numero)
                if ok:
                    self.resultado_mouse.config(text=f"✅ Número de Parte Cargado", foreground="green")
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
                    self.mostrar_ventana_pequena()
            else:
                self.resultado_mouse.config(text="❌ Número de Parte no encontrado", foreground="red")
                self.mostrar_ventana_pequena()
                # Mostrar alerta de código no encontrado
                self.mostrar_alerta_parte_no_encontrada(codigo)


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
        self.meta = 0
        self.parte_fija = None
        self.codigos_guardados = cargar_codigos_guardados()
        self.control_visibilidad = control_visibilidad
        self.sesion_cargada = False
        # AGREGAR ESTA LÍNEA PARA GUARDAR LA REFERENCIA AL PANEL ADMIN
        self.panel_admin = None
        # Temporizador para deshabilitar escaneo
        self.tiempo_deshabilitado_segundos = 7
        self.escaneo_habilitado = True
        self.timer_activo = False
        
        # Letrero temporal
        self.letrero_temporal = LetreroTemporal(self.root)

        try:
            meta_path = recurso_absoluto("meta_value.txt")
            if os.path.exists(meta_path):
                os.remove(meta_path)
                print("🗑️ Archivo meta_value.txt eliminado para empezar en 0")
        except:
            pass
            
        # Inicializar contador en 0
        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_blanca'):
            self.control_visibilidad.ventana_blanca.actualizar_contador(0, 0)

        # Configuración de la interfaz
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

        # AGREGAR BOTÓN DE LICENCIA AL FRAME LATERAL
        self.agregar_boton_licencia()
    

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
            # Si no hay logo, mantener el texto original con botón X
            btn_cerrar_programa = ttk.Button(
                self.bloque_frame, 
                text="❌ Cerrar Programa", 
                command=self.intentar_cerrar,
                style="Danger.TButton"
            )
            btn_cerrar_programa.pack(pady=(20, 5))

        # AHORA CREAR EL FRAME DEL ESCÁNER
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

        self.frame_parte_fija.grid_rowconfigure(0, weight=0)
        self.frame_parte_fija.grid_rowconfigure(1, weight=1)
        self.frame_parte_fija.grid_columnconfigure(0, weight=1)

        self.label_instruccion = ttk.Label(
            self.frame_parte_fija,
            text="🔍 Esperando Número de Parte...",
            font=("Segoe UI", 12, "bold"),
            background="#e8f4fd",
            anchor="w"
        )
        self.label_instruccion.grid(row=0, column=0, sticky="nw", padx=10, pady=(2, 0))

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
        letrero_zona = tk.Label(
            top_section_frame,
            text="⚠️ ZONA DE ESCANEO DE CÓDIGOS ⚠️",
            font=("Segoe UI", 20, "bold"),
            bg="#fff3cd",
            fg="#856404",
            relief=tk.RIDGE,
            bd=1,
            padx=1,
            pady=1
        )
        letrero_zona.pack(side="left", fill="both", expand=True, padx=(1, 1), pady=1)

        # Botones (lado derecho)
        botones_derecha = tk.Frame(top_section_frame, bg="#f5f5f5")
        botones_derecha.pack(side="right")

        btn_historial = ttk.Button(botones_derecha, text="📚 Historial", command=self.historial.mostrar_historial, style="Warning.TButton")
        btn_historial.pack(side="left", padx=(0, 5))

        btn_buscar = ttk.Button(botones_derecha, text="🔍 Buscar/Eliminar", command=self.mostrar_buscador, style="Warning.TButton")
        btn_buscar.pack(side="left", padx=(0, 5))

        btn_resetear = ttk.Button(botones_derecha, text="🔄 Restablecer", command=self.solicitar_resetear_sesion, style="Warning.TButton")
        btn_resetear.pack(side="left", padx=(0, 5))
        
        btn_licencia = ttk.Button(botones_derecha, text="🔐 Información de Licencia",command=self.mostrar_info_licencia , style="Warning.TButton")
        btn_licencia.pack(pady=5)






        # Campo de entrada de códigos
        self.entry = ttk.Entry(
            self.escaner_frame, 
            font=("Segoe UI", 15),
        )
        self.entry.pack(fill="x", pady=(0, 0), ipady=8)
        self.entry.focus()
        self.entry.bind("<Return>", self.agregar_codigo)
        
        # NUEVO: Label para mostrar el temporizador
        self.timer_label = ttk.Label(
            self.escaner_frame,
            text="✅ Listo para escanear",
            font=("Segoe UI", 10),
            foreground="green"
        )
        self.timer_label.pack(pady=(5, 0))

        # Lista de códigos escaneados
        self.lista = tk.Listbox(self.escaner_frame, height=4, font=("Segoe UI", 10))
        self.lista.pack(fill="both", expand=True, pady=(0, 5))

        style.configure("Warning.TButton", background="#f0ad4e", foreground="black")
        style.configure("Danger.TButton", background="#d9534f", foreground="black")
        
        threading.Thread(target=self.observar_cambios_meta, daemon=True).start()
        threading.Thread(target=self.observar_estado_bloqueo, daemon=True).start()
        
        # Verificar si hay sesión disponible al iniciar
        self.root.after(1500, self.verificar_sesion_disponible)
        self.root.after(1000, self.ejecutar_mouse_inicio)
  # 🆕 AGREGAR ESTE MÉTODO FALTANTE
    def set_panel_admin(self, panel_admin):
        """Establece la referencia al panel de administración"""
        self.panel_admin = panel_admin
        print("✅ Panel de administración conectado a AppBloqueo")

    # 🆕 AGREGAR TAMBIÉN EL MÉTODO PARA MOSTRAR EL PANEL ADMIN
    def mostrar_panel_admin(self):
        """Muestra el panel de administración con verificación de contraseña"""
        # Primero verificar contraseña
        if not self.verificar_contrasena_admin():
            return
        
        # Si la contraseña es correcta, mostrar el panel
        if self.panel_admin:
            self.panel_admin.mostrar_panel_administrador()
        else:
            messagebox.showerror("Error", "Panel de administración no disponible")

    # 🆕 AGREGAR EL MÉTODO DE VERIFICACIÓN DE CONTRASEÑA
    def verificar_contrasena_admin(self):
        """Verifica la contraseña de administrador"""
        ventana_pass = tk.Toplevel(self.root)
        ventana_pass.title("Contraseña de Administrador")
        ventana_pass.geometry("300x150+600+400")
        ventana_pass.attributes("-topmost", True)
        ventana_pass.resizable(False, False)
        ventana_pass.grab_set()
        
        tk.Label(ventana_pass, text="Contraseña de administrador:").pack(pady=15)
        
        entry_pass = tk.Entry(ventana_pass, show="*")
        entry_pass.pack(pady=5, padx=20, fill="x")
        entry_pass.focus()
        
        resultado = [False]
        
        def verificar():
            if entry_pass.get() == "ADMIN_AUDI_2024":
                resultado[0] = True
                ventana_pass.destroy()
            else:
                messagebox.showerror("Error", "Contraseña incorrecta")
                entry_pass.delete(0, tk.END)
                entry_pass.focus()
                
        entry_pass.bind("<Return>", lambda e: verificar())
        tk.Button(ventana_pass, text="Aceptar", command=verificar).pack(pady=10)
        
        ventana_pass.wait_window()
        return resultado[0]

    # 🆕 AGREGAR BOTÓN AL PANEL LATERAL
    def agregar_boton_administrador(self):
        """Agrega el botón de administrador al frame lateral"""
        try:
            # Botón de Panel de Administración
            btn_admin = tk.Button(
                self.bloque_frame, 
                text="🔧 Panel Administrador", 
                command=self.mostrar_panel_admin,
                bg="#8B4513",  # Color marrón
                fg="white",
                font=("Arial", 10, "bold"),
                relief="raised",
                padx=10,
                pady=5
            )
            btn_admin.pack(pady=10)
            
        except Exception as e:
            print(f"⚠️ Error agregando botón administrador: {e}")    




    def agregar_boton_licencia(self):
        """Agrega el botón de licencia al frame lateral"""
        try:
            # Logo (si existe)
            #img = Image.open(recurso_absoluto("logo.png"))
            #img = img.resize((200, 80), Image.Resampling.LANCZOS)
            self.logo_img = ImageTk.PhotoImage(img)
            #lbl_logo = tk.Label(self.bloque_frame, image=self.logo_img, bg="white")
            #lbl_logo.pack(pady=(15, 10))
        except Exception:
            # Si no hay logo, solo agregar el título
            lbl_titulo = tk.Label(self.bloque_frame, text="🔐 SISTEMA DE ESCANEO", 
                                font=("Arial", 12, "bold"), bg="white")
            #lbl_titulo.pack(pady=(15, 10))
        # Botón cerrar programa
        btn_cerrar_programa = ttk.Button(
            self.bloque_frame, 
            text="❌ Cerrar Programa", 
            command=self.intentar_cerrar,
            style="Danger.TButton"
        )
        #btn_cerrar_programa.pack(pady=5)

    def mostrar_info_licencia(self):
        """Muestra la información de la licencia"""
        sistema_licencias.mostrar_ventana_licencia()


    # ========== MÉTODO PRINCIPAL AGREGAR CÓDIGO ==========
    def agregar_codigo(self, event=None):
        codigo = self.entry.get().strip()
        
        print(f"🔍 CÓDIGO RECIBIDO: '{codigo}'")
        
        if not codigo:
            return

        if not self.escaneo_habilitado:
            self.mostrar_mensaje_emergente("ESPERA",f"⏳ Por favor espera {self.tiempo_deshabilitado_segundos} segundos entre cada escaneo")
            self.entry.delete(0, tk.END)
            return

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

        # ✅ PROCESAR CÓDIGO CON SECUENCIA CORREGIDA
        self.procesar_codigo_con_secuencia(codigo, codigo_normalizado)

    def procesar_codigo_con_secuencia(self, codigo, codigo_normalizado):
        """Procesa el código con la secuencia corregida"""
        print("🔄 INICIANDO PROCESAMIENTO CON SECUENCIA...")
        
        # ✅ PASO 1: Limpiar campo inmediatamente
        self.entry.delete(0, tk.END)
        
        # ✅ PASO 2: Agregar código a la lista
        self.codigos.append(codigo)
        self.lista.insert(tk.END, f"{len(self.codigos)}. {codigo}")
        
        # ✅ PASO 3: Guardar en archivos
        guardar_escaneo_continuo(codigo, self.parte_fija)
        self.guardar_sesion_actual()
        self.codigos_guardados.add(codigo_normalizado)
        
        # ✅ PASO 4: Actualizar contador
        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_blanca'):
            self.control_visibilidad.ventana_blanca.actualizar_contador(self.meta, len(self.codigos))
        
        # ✅ PASO 5: VERIFICAR SI SE ALCANZÓ LA META - DETENER SECUENCIA SI ES ASÍ
        if len(self.codigos) >= self.meta:
            print("🎯 META ALCANZADA - DETENIENDO SECUENCIA NORMAL")
            self.entry.config(state=tk.DISABLED)
            self.timer_label.config(text="🎯 Meta alcanzada", foreground="red")
            
            # ✅ CERRAR TODOS LOS LETREROS INMEDIATAMENTE
            self.letrero_temporal.cerrar_letrero()
            
            # ✅ MOSTRAR SOLO UN LETRERO FINAL Y LUEGO IMPRIMIR
            self.letrero_temporal.mostrar_letrero("✅ META COMPLETADA - PREPARANDO IMPRESIÓN...", 2000)
            
            # Esperar y luego imprimir
            self.root.after(2500, self.imprimir_automatico)
            return  # ✅ SALIR INMEDIATAMENTE, NO EJECUTAR SECUENCIA NORMAL
        
        # ✅ PASO 6: SI NO SE ALCANZÓ LA META, EJECUTAR SECUENCIA NORMAL 
        self.ejecutar_secuencia_letreros()

    def ejecutar_secuencia_letreros(self):
        """Ejecuta la secuencia completa de letreros de forma sincronizada"""
        print("🎬 INICIANDO SECUENCIA DE LETREROS...")
        
        # Usar UNA sola instancia del letrero temporal
        letrero = self.letrero_temporal
        
        # Secuencia con delays acumulativos
        letrero.mostrar_letrero("⚡ CÓDIGO PROCESANDO...", 1500)
        self.root.after(1600, lambda: letrero.mostrar_letrero("✅ CÓDIGO VÁLIDO - GUARDANDO...", 1500))
        self.root.after(3200, lambda: letrero.mostrar_letrero("📁 GUARDANDO EN BASE DE DATOS...", 1500))
        self.root.after(4800, lambda: letrero.mostrar_letrero(f"⏳ ESPERA {self.tiempo_deshabilitado_segundos} SEGUNDOS\n\n🔄 PREPARANDO PARA NUEVA PIEZA...", 2000))
        self.root.after(4800, self.iniciar_deshabilitacion)

    def iniciar_deshabilitacion(self):
               # Mostrar letrero final
        self.letrero_temporal.mostrar_letrero("✅ LISTO - ESCANEA NUEVA PIEZA", 1500)
        """Inicia el período de deshabilitación después de los letreros"""
        print("🚫 INICIANDO DESHABILITACIÓN TEMPORAL...")
        
        self.escaneo_habilitado = False
        self.timer_activo = True
        self.entry.config(state=tk.DISABLED)
        self.entry.delete(0, tk.END)
        self.root.focus()
        # Iniciar cuenta regresiva después del letrero final
        self.root.after(100, lambda: self.actualizar_cuenta_regresiva(self.tiempo_deshabilitado_segundos))

    def actualizar_cuenta_regresiva(self, segundos_restantes):
        """Actualiza la cuenta regresiva en el label"""
        if segundos_restantes > 0 and self.timer_activo:
            self.timer_label.config(
                text=f"⏳ Listo en {segundos_restantes} segundos...", 
                foreground="orange"
            )
            self.root.after(1000, self.actualizar_cuenta_regresiva, segundos_restantes - 1)
        elif self.timer_activo:
            # Cuando llega a 0, habilitar el escaneo
            self.habilitar_escaneo()

    def habilitar_escaneo(self):
        """Habilita el escaneo después del tiempo de espera"""
        self.escaneo_habilitado = True
        self.timer_activo = False
        self.entry.config(state=tk.NORMAL)
        self.entry.delete(0, tk.END)
        self.entry.focus()
        self.timer_label.config(text="✅ Listo para escanear nueva pieza", foreground="green")
        print("✅ Escaneo habilitado y campo listo")


    def procesar_codigo_valido(self, codigo, codigo_normalizado):
        """Procesa un código válido después del letrero de procesamiento"""
        # Mostrar letrero de éxito
        letrero_exito = self.letrero_temporal.mostrar_letrero("✅ CÓDIGO VÁLIDO - GUARDANDO...", 1000)
        
        # ✅ LIMPIAR EL CAMPO INMEDIATAMENTE
        self.entry.delete(0, tk.END)
        print("✅ Campo limpiado inmediatamente después de validar")

        # AGREGAR CÓDIGO A LA LISTA
        self.codigos.append(codigo)
        self.lista.insert(tk.END, f"{len(self.codigos)}. {codigo}")

        # GUARDAR EN ARCHIVO DE ESCANEOS CONTINUOS
        guardar_escaneo_continuo(codigo, self.parte_fija)
        
        # GUARDAR SESIÓN INMEDIATAMENTE
        self.guardar_sesion_actual()
        
        # ACTUALIZAR CACHE LOCAL
        self.codigos_guardados.add(codigo_normalizado)

        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_blanca'):
            self.control_visibilidad.ventana_blanca.actualizar_contador(self.meta, len(self.codigos))

        # ESPERAR A QUE TERMINE EL LETRERO DE ÉXITO ANTES DE MOSTRAR ESPERA
        self.root.after(1100, self.iniciar_espera_entre_escaneos)

    def iniciar_espera_entre_escaneos(self):
        """Inicia la secuencia de espera entre escaneos"""
        # Mostrar letrero de espera
        self.mostrar_letrero_espera_entre_escaneos()
        
        # NUEVO: Deshabilitar escaneo temporalmente
        self.deshabilitar_escaneo_temporal()

        if len(self.codigos) >= self.meta:
            # Si se alcanza la meta, deshabilitar permanentemente hasta reset
            self.entry.config(state=tk.DISABLED)
            self.timer_label.config(text="🎯 Meta alcanzada", foreground="red")
            self.imprimir_automatico()

    def mostrar_letrero_mouse(self, mensaje, duracion=2500):
        """Muestra letrero temporal para operaciones de mouse usando la instancia global"""
        # Usar la instancia global del letrero temporal
        if hasattr(self, 'letrero_temporal') and self.letrero_temporal:
            return self.letrero_temporal.mostrar_letrero(mensaje, duracion)
        else:
            print(f"⚠️ No hay instancia de letrero temporal disponible para: {mensaje}")
            return None

    def deshabilitar_escaneo_temporal(self):
        """Deshabilita el escaneo temporalmente"""
        self.escaneo_habilitado = False
        self.timer_activo = True
        self.entry.config(state=tk.DISABLED)
        
        # ✅ FORZAR LIMPIEZA DEL CAMPO Y QUITAR EL FOCO
        self.entry.delete(0, tk.END)
        print("🔄 Campo limpiado y deshabilitado en deshabilitar_escaneo_temporal")
        
        # Asegurar que el campo pierda el foco para evitar que se siga escribiendo
        self.root.focus()
        #LETREROS

        self.ejecutar_secuencia_letreros()
        print(f"⏳ Escaneo deshabilitado por {self.tiempo_deshabilitado_segundos} segundos")
        
        # Esperar a que termine el letrero de espera antes de iniciar la cuenta regresiva
        self.root.after(2100, self.iniciar_cuenta_regresiva)

    def iniciar_cuenta_regresiva(self):
        """Inicia la cuenta regresiva después de que termina el letrero de espera"""
        self.actualizar_cuenta_regresiva(self.tiempo_deshabilitado_segundos)

    def habilitar_campo_escaneo(self):
        """Habilita el campo de escaneo después del letrero de listo"""
        self.entry.config(state=tk.NORMAL)
        
        # ✅ LIMPIAR CUALQUIER TEXTO RESIDUAL Y DAR FOCO
        self.entry.delete(0, tk.END)
        self.entry.focus()
        
        self.timer_label.config(text="✅ Listo para escanear nueva pieza", foreground="green")
        print("✅ Escaneo habilitado y campo listo")

    def actualizar_cuenta_regresiva(self, segundos_restantes):
        """Actualiza la cuenta regresiva en el label"""
        if segundos_restantes > 0 and self.timer_activo:
            if segundos_restantes == self.tiempo_deshabilitado_segundos:
                # Mensaje inicial (después del letrero de espera)
                self.timer_label.config(
                    text=f"⏳ Esperando nueva pieza... {segundos_restantes}s", 
                    foreground="orange"
                )
            else:
                # Mensaje de cuenta regresiva normal
                self.timer_label.config(
                    text=f"⏳ Listo en {segundos_restantes} segundos...", 
                    foreground="orange"
                )
            self.root.after(1000, self.actualizar_cuenta_regresiva, segundos_restantes - 1)
        elif self.timer_activo:
            # Cuando llega a 0, habilitar el escaneo
            self.habilitar_escaneo()

    # MODIFICAR también el método que maneja el evento Enter
    def agregar_codigo(self, event=None):
        codigo = self.entry.get().strip()
        
        print(f"🔍 CÓDIGO RECIBIDO: '{codigo}'")
        
        if not codigo:
            return

        if not self.escaneo_habilitado:
            self.mostrar_mensaje_emergente("ESPERA", 
                                        f"⏳ Por favor espera {self.tiempo_deshabilitado_segundos} segundos entre cada escaneo")
            self.entry.delete(0, tk.END)
            return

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

        # ✅ MOSTRAR PRIMER LETRERO INMEDIATAMENTE Y PROCESAR
        self.letrero_temporal.mostrar_letrero("⚡ CÓDIGO PROCESANDO...", 1500)
        
        # Programar el procesamiento después del primer letrero
        self.root.after(100, lambda: self.procesar_codigo_con_secuencia(codigo, codigo_normalizado))

    def _procesar_codigo(self):
        """Método interno para procesar el código escaneado"""
        codigo = self.entry.get().strip()
        
        print(f"🔍 CÓDIGO RECIBIDO: '{codigo}'")
        
        if not codigo:
            return

        # NUEVO: Verificar si el escaneo está habilitado
        if not self.escaneo_habilitado:
            self.mostrar_mensaje_emergente("ESPERA", 
                                        f"⏳ Por favor espera {self.tiempo_deshabilitado_segundos} segundos entre cada escaneo")
            self.entry.delete(0, tk.END)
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

        # ✅ LIMPIAR EL CAMPO INMEDIATAMENTE DESPUÉS DE VALIDAR
        self.entry.delete(0, tk.END)
        print("✅ Campo limpiado inmediatamente después de validar")

        # AGREGAR CÓDIGO A LA LISTA
        self.codigos.append(codigo)
        self.lista.insert(tk.END, f"{len(self.codigos)}. {codigo}")

        # GUARDAR EN ARCHIVO DE ESCANEOS CONTINUOS
        guardar_escaneo_continuo(codigo, self.parte_fija)
        
        # GUARDAR SESIÓN INMEDIATAMENTE
        self.guardar_sesion_actual()
        
        # NUEVO: Deshabilitar escaneo temporalmente
        self.deshabilitar_escaneo_temporal()
        
        # ACTUALIZAR CACHE LOCAL
        self.codigos_guardados.add(codigo_normalizado)

        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_blanca'):
            self.control_visibilidad.ventana_blanca.actualizar_contador(self.meta, len(self.codigos))

        if len(self.codigos) >= self.meta:
            self.entry.config(state=tk.DISABLED)
            self.timer_label.config(text="🎯 Meta alcanzada", foreground="red")
            self.imprimir_automatico()

    # ========== MÉTODOS DE LA INTERFAZ ==========
    def mostrar_buscador(self):
        """Muestra el buscador de códigos"""
        if hasattr(self, 'buscador_codigos'):
            self.buscador_codigos.mostrar_buscador()

    def mostrar_control(self):
        """Muestra el control de visibilidad"""
        if hasattr(self, 'control_visibilidad'):
            self.control_visibilidad.mostrar_control_visibilidad()

    def solicitar_resetear_sesion(self):
        """Solicita contraseña para resetear la sesión"""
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
        """Resetea la sesión completa"""
        print("🔄 INICIANDO RESETEO COMPLETO DE SESIÓN...")
        
        # Mostrar letrero durante el reseteo
        letrero = self.letrero_temporal.mostrar_letrero("🔄 RESTABLECIENDO SESIÓN COMPLETA...", 2000)
        
        if messagebox.askyesno("Confirmar Reset", 
                            "¿Estás seguro de resetear la sesión completa?\n\n"
                            "Se limpiarán todos los códigos de la sesión actual y se reseteará el formato."):
            
            codigos_a_eliminar = self.codigos.copy() if self.codigos else []
            
            self.codigos.clear()
            self.lista.delete(0, tk.END)
            
            # NUEVO: Resetear el estado del temporizador
            self.escaneo_habilitado = True
            self.timer_activo = False
            self.entry.config(state=tk.NORMAL)
            self.entry.delete(0, tk.END)
            self.entry.focus()
            self.timer_label.config(text="✅ Listo para escanear", foreground="green")
            
            self.parte_fija = None
            self.sesion_cargada = False
            
            self.label_instruccion.config(text="🔍 Esperando el Número de parte...")
            self.label_parte_fija.config(text="NINGUNO", foreground="red")
            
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

    # ========== MÉTODOS PRINCIPALES ==========
    def ejecutar_mouse_inicio(self):
        """Ejecuta el movimiento del mouse al iniciar el programa"""
        print("🖱️ Ejecutando movimiento de mouse al inicio...")
        # Mostrar letrero durante la operación
        self.letrero_temporal.mostrar_letrero("🖱️ INICIALIZANDO POSICIÓN DE MOUSE...", 1500)
        mover_mouse_y_doble_clic()

    def agregar_codigo(self, event=None):
        codigo = self.entry.get().strip()
        
        print(f"🔍 CÓDIGO RECIBIDO: '{codigo}'")
        
        if not codigo:
            return

        # NUEVO: Verificar si el escaneo está habilitado
        if not self.escaneo_habilitado:
            self.mostrar_mensaje_emergente("ESPERA", 
                                        f"⏳ Por favor espera {self.tiempo_deshabilitado_segundos} segundos entre cada escaneo")
            self.entry.delete(0, tk.END)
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

        # AGREGAR CÓDIGO A LA LISTA (SIEMPRE, sin verificar duplicados)
        self.codigos.append(codigo)
        self.lista.insert(tk.END, f"{len(self.codigos)}. {codigo}")

        # GUARDAR EN ARCHIVO DE ESCANEOS CONTINUOS
        guardar_escaneo_continuo(codigo, self.parte_fija)
        
        # GUARDAR SESIÓN INMEDIATAMENTE
        self.guardar_sesion_actual()
        
        # NUEVO: Deshabilitar escaneo temporalmente
        self.deshabilitar_escaneo_temporal()
        
        # ACTUALIZAR CACHE LOCAL
        self.codigos_guardados.add(codigo_normalizado)
        self.entry.delete(0, tk.END)

        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_blanca'):
            self.control_visibilidad.ventana_blanca.actualizar_contador(self.meta, len(self.codigos))

        if len(self.codigos) >= self.meta:
            # Si se alcanza la meta, deshabilitar permanentemente hasta reset
            self.entry.config(state=tk.DISABLED)
            self.timer_label.config(text="🎯 Meta alcanzada", foreground="red")
            self.imprimir_automatico()

    # ========== MÉTODOS DE CONTROL DE ENTRADA ==========
    def _activar_entrada(self):
        """Solo activa la entrada si el escaneo está habilitado y no hay timer activo"""
        try:
            if self.escaneo_habilitado and not self.timer_activo:
                self.entry.config(state=tk.NORMAL)
                self.entry.focus()
        except Exception:
            pass

    def _desactivar_entrada(self):
        """Desactiva la entrada (para cuando MOUSE está activo)"""
        try:
            self.entry.config(state=tk.DISABLED)
        except Exception:
            pass

    # ========== MÉTODOS DE VALIDACIÓN ==========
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

    # ========== MÉTODOS DE SESIÓN ==========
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
                # ✅ MOSTRAR VENTANA PEQUEÑA SI EL USUARIO DECIDIÓ NO CARGAR
                self.mostrar_ventana_pequena()
        else:
            print("🔍 No se encontró sesión para cargar al iniciar")

    def cargar_sesion_en_programa(self, codigos, parte_fija, meta):
        """Carga la sesión en el programa con el proceso secuencial correcto"""
        print("🔄 INICIANDO CARGA SECUENCIAL DE SESIÓN...")
        
        # ✅ OCULTAR VENTANA PEQUEÑA AL COMENZAR A CARGAR SESIÓN
        self.ocultar_ventana_pequena()
        
        # PASO 1: PRIMERO PROCESAR LA PARTE FIJA EN MOUSE
        if parte_fija and hasattr(self, 'mouse_app'):
            print(f"📤 PASO 1: Enviando parte fija a MOUSE: {parte_fija}")
            
            # Procesar la parte fija en MOUSE
            resultado_mouse = self.mouse_app.procesar_parte_fija_cargada(parte_fija)
            
            if not resultado_mouse:
                # ✅ MOSTRAR VENTANA PEQUEÑA SI HUBO ERROR
                self.mostrar_ventana_pequena()
                messagebox.showerror("Error", 
                                   f"No se pudo cargar la etiqueta para la parte fija:\n\n"
                                   f"📋 {parte_fija}\n\n"
                                   f"Verifique que la parte exista en la base de datos.")
                return
        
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
        
        # ✅ MOSTRAR VENTANA PEQUEÑA DESPUÉS DE CARGAR LA SESIÓN
        if len(self.codigos) >= self.meta:
            self.entry.config(state=tk.DISABLED)
            # Si ya está completa, mostrar ventana pequeña inmediatamente
            self.mostrar_ventana_pequena()
            messagebox.showinfo("Sesión Cargada", 
                              f"Sesión cargada exitosamente.\n"
                              f"Ya se alcanzó la meta de {self.meta} códigos.\n"
                              f"Presiona 'Restablecimiento de sesión' si deseas empezar de nuevo.")
        else:
            self.entry.config(state=tk.NORMAL)
            # Si no está completa, mostrar ventana pequeña después de un delay
            #self.root.after(1500, self.mostrar_ventana_pequena)
        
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

        # Guardar sesión actual
        self.guardar_sesion_actual()

    # ========== MÉTODOS DE OBSERVACIÓN ==========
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

    # ========== MÉTODOS DE IMPRESIÓN ==========
    def imprimir_automatico(self):
        """Función de impresión con letrero temporal CORREGIDA"""
        print("🖨️ INICIANDO IMPRESIÓN AUTOMÁTICA...")
        
        # ✅ CERRAR CUALQUIER LETRERO PREVIO
        self.letrero_temporal.cerrar_letrero()
        
        # Crear letrero temporal para esta operación
        temp_root = tk.Tk()
        temp_root.withdraw()
        letrero_temp = LetreroTemporal(temp_root)
        letrero_instance = letrero_temp.mostrar_letrero("🖨️ PREPARANDO IMPRESIÓN EN NICELABEL...", 3000)
        
        def ejecutar_impresion():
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

                if self.root.winfo_exists():
                    try:
                        self.root.lift()
                        win32gui.SetForegroundWindow(self.root.winfo_id())
                    except Exception:
                        pass
                
                # ✅ GUARDAR HISTORIAL ANTES DE RESETEAR
                print("💾 GUARDANDO CÓDIGOS EN HISTORIAL CSV (SESIÓN COMPLETADA)")
                guardar_codigos_completos(self.codigos)
                
                if exportar_excel_y_copia():
                    print("✅ Exportación a Excel completada")
                
                # ✅ RESETEAR DESPUÉS DE IMPRIMIR
                self.resetear()
                with open(recurso_absoluto("estado_bloqueo.txt"), "w", encoding="utf-8") as f:
                    f.write("MOUSE_ACTIVO")
                
                # ✅ ENFOCAR MOUSE DESPUÉS DE IMPRIMIR
                self.enfocar_mouse_despues_impresion()
                
                # Cerrar letrero temporal
                letrero_instance.cerrar_letrero()
                temp_root.destroy()
                
            else:
                # Cerrar letrero si hay error
                if letrero_instance:
                    letrero_instance.cerrar_letrero()
                temp_root.destroy()
                messagebox.showerror("Error", "No se encontró la ventana de NiceLabel abierta")
        
        # Ejecutar impresión después del letrero
        temp_root.after(3100, ejecutar_impresion)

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
        
        # NUEVO: Asegurar que el escaneo esté habilitado al resetear
        self.escaneo_habilitado = True
        self.timer_activo = False
        self.entry.config(state=tk.NORMAL)
        self.entry.delete(0, tk.END)
        self.entry.focus()
        self.timer_label.config(text="✅ Listo para escanear", foreground="green")
        
        self.parte_fija = None
        self.sesion_cargada = False
        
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

    # ========== MÉTODOS DE VENTANA PEQUEÑA ==========
    def mostrar_ventana_pequena_despues_reset(self):
        """Muestra la ventana pequeña después de resetear"""
        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_pequena'):
            self.control_visibilidad.ventana_pequena.mostrar()

    def ocultar_ventana_pequena(self):
        """Oculta la ventana pequeña"""
        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_pequena'):
            self.control_visibilidad.ventana_pequena.ocultar()
    
    def mostrar_ventana_pequena(self):
        """Muestra la ventana pequeña"""
        if hasattr(self, 'control_visibilidad') and hasattr(self.control_visibilidad, 'ventana_pequena'):
            self.control_visibilidad.ventana_pequena.mostrar()

    # ========== MÉTODOS DE MENSAJES ==========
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

    # ========== MÉTODO DE CIERRE ==========
    def intentar_cerrar(self):
        def validar():
            if entry.get() == CONTRASENA_CORRECTA:
                # ✅ SIEMPRE GUARDAR LA SESIÓN ACTUAL ANTES DE CERRAR
                if self.codigos:  # Si hay códigos en la sesión actual
                    print(f"💾 Guardando sesión antes de cerrar: {len(self.codigos)} códigos")
                    guardar_sesion_actual(self.codigos, self.parte_fija, self.meta)
                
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

# ========== PANEL ADMINISTRADOR ==========
class PanelAdministrador:
    def __init__(self, sistema_licencias, sistema_activacion):
        self.sistema_licencias = sistema_licencias
        self.sistema_activacion = sistema_activacion
    
    def mostrar_panel_administrador(self):
        """Muestra el panel completo de administración"""
        # Verificar contraseña de administrador primero
        if not self._solicitar_autorizacion_admin():
            return
        
        ventana = tk.Toplevel()
        ventana.title("🔧 Panel de Administración - Sistema de Licencias")
        ventana.geometry("800x600+400+200")
        ventana.resizable(False, False)
        ventana.attributes("-topmost", True)
        
        notebook = ttk.Notebook(ventana)
        notebook.pack(fill="both", expand=True, padx=10, pady=10)
        
        # Pestaña de Generación de Códigos
        frame_codigos = ttk.Frame(notebook)
        notebook.add(frame_codigos, text="🎫 Generar Códigos")
        
        # Pestaña de Información del Sistema
        frame_sistema = ttk.Frame(notebook)
        notebook.add(frame_sistema, text="💻 Información del Sistema")
        
        # Pestaña de Gestión de Licencias
        frame_licencias = ttk.Frame(notebook)
        notebook.add(frame_licencias, text="🔑 Gestión de Licencias")
        
        self._configurar_pestana_codigos(frame_codigos)
        self._configurar_pestana_sistema(frame_sistema)
        self._configurar_pestana_licencias(frame_licencias)
    
    def _solicitar_autorizacion_admin(self):
        """Solicita contraseña de administrador"""
        ventana_pass = tk.Toplevel()
        ventana_pass.title("Autorización Requerida")
        ventana_pass.geometry("300x150+600+400")
        ventana_pass.attributes("-topmost", True)
        ventana_pass.resizable(False, False)
        ventana_pass.grab_set()
        
        tk.Label(ventana_pass, text="Contraseña de administrador:").pack(pady=15)
        
        entry_pass = tk.Entry(ventana_pass, show="*")
        entry_pass.pack(pady=5, padx=20, fill="x")
        entry_pass.focus()
        
        resultado = [False]  # Usar lista para modificar en closure
        
        def verificar():
            if entry_pass.get() == "ADMIN_AUDI_2024":
                resultado[0] = True
                ventana_pass.destroy()
            else:
                messagebox.showerror("Error", "Contraseña incorrecta")
                entry_pass.delete(0, tk.END)
                entry_pass.focus()
                
        entry_pass.bind("<Return>", lambda e: verificar())
        tk.Button(ventana_pass, text="Aceptar", command=verificar).pack(pady=10)
        
        ventana_pass.wait_window()  # Esperar hasta que se cierre
        return resultado[0]
    
    def _configurar_pestana_codigos(self, parent):
        """Configura la pestaña de generación de códigos"""
        # Título
        tk.Label(parent, text="🎫 GENERADOR DE CÓDIGOS DE ACTIVACIÓN", 
                font=("Arial", 14, "bold")).pack(pady=10)
        
        # Frame de configuración
        frame_config = tk.Frame(parent)
        frame_config.pack(fill="x", padx=20, pady=10)
        
        # Tipo de activación
        tk.Label(frame_config, text="Tipo de Activación:", font=("Arial", 11)).grid(row=0, column=0, sticky="w", pady=5)
        self.combo_tipo = ttk.Combobox(frame_config, values=[
            "prueba_extra", 
            "extension_30d", 
            "extension_60d",
            "extension_90d",
            "reactivacion_ilimitada"
        ], width=20)
        self.combo_tipo.set("prueba_extra")
        self.combo_tipo.grid(row=0, column=1, sticky="w", padx=10, pady=5)
        
        # Días extra
        tk.Label(frame_config, text="Días adicionales:", font=("Arial", 11)).grid(row=1, column=0, sticky="w", pady=5)
        self.entry_dias = tk.Entry(frame_config, width=10)
        self.entry_dias.insert(0, "30")
        self.entry_dias.grid(row=1, column=1, sticky="w", padx=10, pady=5)
        
        # Hash del sistema objetivo
        tk.Label(frame_config, text="Hash del Sistema (opcional):", font=("Arial", 11)).grid(row=2, column=0, sticky="w", pady=5)
        self.entry_hash = tk.Entry(frame_config, width=40)
        self.entry_hash.grid(row=2, column=1, sticky="w", padx=10, pady=5)
        
        # Botón para generar código
        btn_generar = tk.Button(parent, text="🔄 Generar Código de Activación", 
                               command=self._generar_codigo,
                               bg="green", fg="white", font=("Arial", 12, "bold"),
                               padx=20, pady=10)
        btn_generar.pack(pady=20)
        
        # Área para mostrar el código generado
        self.frame_resultado = tk.Frame(parent, relief="solid", bd=1, bg="#f0f0f0")
        self.frame_resultado.pack(fill="x", padx=20, pady=10)
        self.frame_resultado.pack_forget()  # Ocultar inicialmente
        
        # Información del sistema actual
        frame_info = tk.Frame(parent)
        frame_info.pack(fill="x", padx=20, pady=10)
        
        info_text = f"""
💻 INFORMACIÓN DEL SISTEMA ACTUAL:
Equipo: {os.environ.get('COMPUTERNAME', 'Desconocido')}
Usuario: {os.environ.get('USERNAME', 'Desconocido')}
Hash del Sistema: {self.sistema_licencias.generar_hash_sistema()}
        """
        tk.Label(frame_info, text=info_text, font=("Consolas", 9), 
                justify="left", bg="#e8f4fd").pack(fill="x")
    
    def _generar_codigo(self):
        """Genera un código de activación"""
        try:
            tipo = self.combo_tipo.get()
            dias = int(self.entry_dias.get())
            hash_objetivo = self.entry_hash.get().strip()
            
            if dias <= 0:
                messagebox.showerror("Error", "Los días deben ser un número positivo")
                return
            
            # Generar código
            codigo, datos = self.sistema_activacion.generar_codigo_activacion(tipo, dias)
            
            # Si se especificó un hash objetivo, actualizarlo
            if hash_objetivo:
                datos["hash_sistema"] = hash_objetivo
                # Regenerar el archivo con el hash específico
                with open(self.sistema_activacion.archivo_activacion, "w") as f:
                    json.dump(datos, f, indent=2)
            
            # Mostrar resultado
            self._mostrar_resultado_codigo(codigo, datos, hash_objetivo)
            
        except ValueError:
            messagebox.showerror("Error", "Por favor ingrese un número válido de días")
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo generar el código: {str(e)}")
    
    def _mostrar_resultado_codigo(self, codigo, datos, hash_objetivo):
        """Muestra el código generado"""
        # Mostrar frame de resultado
        self.frame_resultado.pack(fill="x", padx=20, pady=10)
        
        # Limpiar contenido anterior
        for widget in self.frame_resultado.winfo_children():
            widget.destroy()
        
        # Título
        tk.Label(self.frame_resultado, text="✅ CÓDIGO GENERADO EXITOSAMENTE", 
                font=("Arial", 12, "bold"), bg="#f0f0f0").pack(pady=5)
        
        # Código en grande
        frame_codigo = tk.Frame(self.frame_resultado, bg="#f0f0f0")
        frame_codigo.pack(fill="x", pady=5)
        
        tk.Label(frame_codigo, text="CÓDIGO:", font=("Arial", 10, "bold"), bg="#f0f0f0").pack()
        tk.Label(frame_codigo, text=codigo, font=("Courier", 16, "bold"), 
                bg="#ffffff", relief="solid", bd=1, padx=10, pady=5).pack(pady=5)
        
        # Información del código
        info_frame = tk.Frame(self.frame_resultado, bg="#f0f0f0")
        info_frame.pack(fill="x", pady=5)
        
        info_text = f"""
📋 INFORMACIÓN DEL CÓDIGO:
• Tipo: {datos['tipo']}
• Días extra: {datos['dias_extra']}
• Hash del sistema: {hash_objetivo if hash_objetivo else datos['hash_sistema']}
• ID único: {datos['codigo_id']}
• Fecha generación: {datos['fecha_generacion']}
• Usos permitidos: {datos['usos_permitidos']}

⚠️ ENTREGUE ESTE CÓDIGO AL CLIENTE PARA QUE ACTIVE EL PROGRAMA
        """
        tk.Label(info_frame, text=info_text, font=("Consolas", 9), 
                justify="left", bg="#f0f0f0").pack(fill="x")
        
        # Botones de acción
        btn_frame = tk.Frame(self.frame_resultado, bg="#f0f0f0")
        btn_frame.pack(pady=10)
        
        tk.Button(btn_frame, text="📋 Copiar al Portapapeles", 
                 command=lambda: self._copiar_al_portapapeles(codigo),
                 bg="#2196F3", fg="white").pack(side="left", padx=5)
        
        tk.Button(btn_frame, text="💾 Guardar en Archivo", 
                 command=lambda: self._guardar_codigo_archivo(codigo, datos),
                 bg="#4CAF50", fg="white").pack(side="left", padx=5)
        
        tk.Button(btn_frame, text="🖨️ Imprimir", 
                 command=lambda: self._imprimir_codigo(codigo, datos),
                 bg="#FF9800", fg="white").pack(side="left", padx=5)
    
    def _copiar_al_portapapeles(self, codigo):
        """Copia el código al portapapeles"""
        try:
            import pyperclip
            pyperclip.copy(codigo)
            messagebox.showinfo("Éxito", "Código copiado al portapapeles")
        except:
            # Fallback para sistemas sin pyperclip
            self.clipboard_clear()
            self.clipboard_append(codigo)
            messagebox.showinfo("Éxito", "Código copiado al portapapeles")
    
    def _guardar_codigo_archivo(self, codigo, datos):
        """Guarda el código en un archivo"""
        try:
            from datetime import datetime
            fecha = datetime.now().strftime("%Y%m%d_%H%M%S")
            nombre_archivo = f"codigo_activacion_{fecha}.txt"
            
            contenido = f"""
CÓDIGO DE ACTIVACIÓN - SISTEMA AUDI SCANNER
===========================================

CÓDIGO: {codigo}

INFORMACIÓN:
• Tipo: {datos['tipo']}
• Días extra: {datos['dias_extra']}
• Hash del sistema: {datos['hash_sistema']}
• ID único: {datos['codigo_id']}
• Fecha generación: {datos['fecha_generacion']}
• Usos permitidos: {datos['usos_permitidos']}

INSTRUCCIONES:
1. Entregue este código al cliente
2. El cliente debe ingresarlo en la ventana de activación
3. El código es válido solo para el equipo especificado

⚠️ Este código es de un solo uso y expira después de ser utilizado.
            """
            
            with open(nombre_archivo, "w", encoding="utf-8") as f:
                f.write(contenido)
            
            messagebox.showinfo("Éxito", f"Código guardado en:\n{nombre_archivo}")
            
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo guardar el archivo: {str(e)}")
    
    def _imprimir_codigo(self, codigo, datos):
        """Muestra una versión imprimible del código"""
        ventana_imprimir = tk.Toplevel()
        ventana_imprimir.title("Código de Activación - Versión Imprimible")
        ventana_imprimir.geometry("500x400+500+300")
        
        texto_imprimir = f"""
╔══════════════════════════════════════════════════╗
║           CÓDIGO DE ACTIVACIÓN - AUDI SCANNER    ║
╠══════════════════════════════════════════════════╣
║                                                  ║
║                 CÓDIGO:                          ║
║          {codigo}           ║
║                                                  ║
╠══════════════════════════════════════════════════╣
║ INFORMACIÓN:                                     ║
║ • Tipo: {datos['tipo']:<30} ║
║ • Días extra: {datos['dias_extra']:<25} ║
║ • Fecha: {datos['fecha_generacion'][:10]:<28} ║
║ • ID: {datos['codigo_id']:<30} ║
║                                                  ║
║ INSTRUCCIONES:                                   ║
║ 1. Entregar este código al cliente               ║
║ 2. Ingresar en ventana de activación             ║
║ 3. Válido solo para equipo específico            ║
║                                                  ║
╚══════════════════════════════════════════════════╝
        """
        
        text_widget = tk.Text(ventana_imprimir, font=("Courier", 10), wrap="none")
        scrollbar = tk.Scrollbar(ventana_imprimir, command=text_widget.yview)
        text_widget.config(yscrollcommand=scrollbar.set)
        
        text_widget.insert("1.0", texto_imprimir)
        text_widget.config(state="disabled")
        
        text_widget.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
    
    def _configurar_pestana_sistema(self, parent):
        """Configura la pestaña de información del sistema"""
        tk.Label(parent, text="💻 INFORMACIÓN DEL SISTEMA", 
                font=("Arial", 14, "bold")).pack(pady=10)
        
        # Información detallada del sistema
        info_text = f"""
SISTEMA OPERATIVO:
• Plataforma: {sys.platform}
• Versión Python: {sys.version}

EQUIPO:
• Nombre: {os.environ.get('COMPUTERNAME', 'Desconocido')}
• Usuario: {os.environ.get('USERNAME', 'Desconocido')}
• Directorio: {os.path.abspath('.')}

HASH DEL SISTEMA:
• {self.sistema_licencias.generar_hash_sistema()}

ARCHIVOS DE LICENCIA:
• Licencia: {'✅ EXISTE' if os.path.exists(self.sistema_licencias.archivo_licencia) else '❌ NO EXISTE'}
• Prueba: {'✅ EXISTE' if os.path.exists(self.sistema_licencias.archivo_prueba) else '❌ NO EXISTE'}
• Activación: {'✅ EXISTE' if os.path.exists(self.sistema_activacion.archivo_activacion) else '❌ NO EXISTE'}

ESTADO ACTUAL:
"""
        
        # Agregar estado de la licencia
        estado, mensaje = self.sistema_licencias.verificar_licencia_completa()
        info_text += f"• Estado: {'✅ ACTIVA' if estado else '❌ INACTIVA'}\n"
        info_text += f"• Mensaje: {mensaje}\n"
        
        text_widget = tk.Text(parent, font=("Consolas", 9), wrap="word", height=15)
        scrollbar = tk.Scrollbar(parent, command=text_widget.yview)
        text_widget.config(yscrollcommand=scrollbar.set)
        
        text_widget.insert("1.0", info_text)
        text_widget.config(state="disabled")
        
        text_widget.pack(side="left", fill="both", expand=True, padx=10, pady=10)
        scrollbar.pack(side="right", fill="y", pady=10)
    
    def _configurar_pestana_licencias(self, parent):
        """Configura la pestaña de gestión de licencias"""
        tk.Label(parent, text="🔑 GESTIÓN DE LICENCIAS", 
                font=("Arial", 14, "bold")).pack(pady=10)
        
        # Botones de administración
        btn_frame = tk.Frame(parent)
        btn_frame.pack(pady=20)
        
        tk.Button(btn_frame, text="🔄 Generar Licencia Comercial", 
                 command=self._generar_licencia_comercial,
                 bg="blue", fg="white", font=("Arial", 11),
                 padx=15, pady=8).pack(pady=10)
        
        tk.Button(btn_frame, text="🧹 Limpiar Sistema Completo", 
                 command=self._limpiar_sistema_completo,
                 bg="red", fg="white", font=("Arial", 11),
                 padx=15, pady=8).pack(pady=10)
        
        tk.Button(btn_frame, text="📊 Ver Logs de Seguridad", 
                 command=self._ver_logs_seguridad,
                 bg="orange", fg="white", font=("Arial", 11),
                 padx=15, pady=8).pack(pady=10)
    
    def _generar_licencia_comercial(self):
        """Genera una licencia comercial"""
        try:
            dias = simpledialog.askinteger("Licencia Comercial", 
                                         "Ingrese los días de validez:",
                                         initialvalue=365, minvalue=30, maxvalue=3650)
            if dias:
                self.sistema_licencias.generar_licencia_protegida(dias)
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo generar la licencia: {str(e)}")
    
    def _limpiar_sistema_completo(self):
        """Limpia todo el sistema"""
        if messagebox.askyesno("Confirmar", 
                             "¿Está seguro de limpiar COMPLETAMENTE el sistema?\n\n"
                             "Esto eliminará TODAS las licencias, pruebas y códigos."):
            self.sistema_licencias._ejecutar_limpieza_completa()
            messagebox.showinfo("Éxito", "Sistema limpiado completamente")
    
    def _ver_logs_seguridad(self):
        """Muestra los logs de seguridad"""
        try:
            log_path = recurso_absoluto("security.log")
            if os.path.exists(log_path):
                with open(log_path, "r") as f:
                    contenido = f.read()
                
                ventana_logs = tk.Toplevel()
                ventana_logs.title("Logs de Seguridad")
                ventana_logs.geometry("700x500+300+200")
                
                text_widget = tk.Text(ventana_logs, font=("Consolas", 9), wrap="word")
                scrollbar = tk.Scrollbar(ventana_logs, command=text_widget.yview)
                text_widget.config(yscrollcommand=scrollbar.set)
                
                text_widget.insert("1.0", contenido)
                text_widget.config(state="disabled")
                
                text_widget.pack(side="left", fill="both", expand=True, padx=10, pady=10)
                scrollbar.pack(side="right", fill="y", pady=10)
            else:
                messagebox.showinfo("Logs", "No hay logs de seguridad disponibles")
        except Exception as e:
            messagebox.showerror("Error", f"No se pudieron cargar los logs: {str(e)}")

# ---------- INICIALIZACIÓN ----------
def establecer_estado_inicial():
    estado_path = recurso_absoluto("estado_bloqueo.txt")
    with open(estado_path, "w", encoding="utf-8") as f:
        f.write("MOUSE_ACTIVO")

if __name__ == "__main__":
    try:        
        # 1. Crear instancias del sistema de licencias
        sistema_licencias = SistemaLicenciasMejorado()
        sistema_activacion = SistemaActivacion(sistema_licencias)
        
        # 2. Configurar dependencias
        sistema_licencias.set_sistema_activacion(sistema_activacion)
        
        # 3. Verificar licencia
        licencia_ok = verificar_licencia_al_iniciar(sistema_licencias)
        
        if not licencia_ok:
            print("❌ Licencia no válida, cerrando...")
            os._exit(1)
        
        # 4. Configurar interfaz de activación
        interfaz_activacion = InterfazActivacion(None, sistema_licencias, sistema_activacion)
        sistema_licencias.set_interfaz_activacion(interfaz_activacion)
        
        # 5. Crear panel de administrador
        panel_admin = PanelAdministrador(sistema_licencias, sistema_activacion)
        
        print("🚀 INICIANDO PROGRAMA...")
        establecer_estado_inicial()
        verificar_y_limpiar_archivos_al_inicio()
        crear_tabla_sesion_db()
        
        # 6. CREAR LA VENTANA PRINCIPAL UNA SOLA VEZ
        root = tk.Tk()
        root.withdraw()  # Ocultar temporalmente
        
        # ✅ UNA SOLA INSTANCIA GLOBAL DEL LETRERO
        letrero_temporal_global = LetreroTemporal(root)
        
        # 7. CREAR COMPONENTES PRINCIPALES UNA SOLA VEZ
        control_visibilidad = ControlVisibilidad(root)
        bloqueador_pantalla = BloqueadorPantalla(root)
        
        # Mostrar mensaje de licencia OK
        messagebox.showinfo("Licencia OK", "✅ Licencia verificada correctamente!\nEl programa puede continuar.")
        
        # 8. CREAR APLICACIONES PRINCIPALES
        app_bloqueo = AppBloqueo(root, cantidad=5, control_visibilidad=control_visibilidad)
        mouse_app = MouseApp(root, control_visibilidad=control_visibilidad)
        
        # ✅ CONECTAR EL PANEL DE ADMINISTRADOR
        app_bloqueo.set_panel_admin(panel_admin)
        
        # ✅ ASIGNAR LA MISMA INSTANCIA DEL LETRERO
        app_bloqueo.letrero_temporal = letrero_temporal_global
        mouse_app.letrero_temporal = letrero_temporal_global
        
        # 9. CREAR BUSCADOR
        buscador_codigos = BuscadorCodigos(root, app_bloqueo)
        app_bloqueo.buscador_codigos = buscador_codigos
        
        # 10. CREAR VENTANAS (UNA SOLA VEZ)
        print("🔄 Creando ventanas...")
        ventana_blanca = VentanaBlanca(root)
        ventana_blanca2 = VentanaBlanca2(root)
        ventana_transparente = VentanaTransparente(root)
        ventana_pequena = VentanaPequena(root)
        
        print("✅ TODAS las ventanas creadas exitosamente")
        
        # 11. CONECTAR APLICACIONES ENTRE SÍ
        mouse_app.app_bloqueo = app_bloqueo
        app_bloqueo.mouse_app = mouse_app
        
        # 12. CONECTAR TODO AL CONTROL DE VISIBILIDAD
        control_visibilidad.set_apps(
            app_bloqueo, 
            mouse_app, 
            bloqueador_pantalla,
            ventana_blanca, 
            ventana_blanca2, 
            ventana_transparente, 
            ventana_pequena
        )
        app_bloqueo.control_visibilidad = control_visibilidad
        
        # 13. MOSTRAR INTERFAZ PRINCIPAL
        print("🎯 MOSTRANDO INTERFAZ PRINCIPAL...")
        root.deiconify()  # Mostrar la ventana principal
        root.lift()       # Traer al frente
        root.focus_force() # Forzar el foco
        
        # 14. INICIAR LOOP PRINCIPAL
        print("🎯 SISTEMA INICIALIZADO CORRECTAMENTE - EJECUTANDO...")
        root.mainloop()
        
    except Exception as e:
        print(f"❌ ERROR CRÍTICO: {e}")
        import traceback
        traceback.print_exc()
        os._exit(1)