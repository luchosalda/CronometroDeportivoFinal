"""
============================================
SISTEMA DE CRONOMETRAJE DEPORTIVO
Version con historial acumulativo en Excel y PDF
============================================
"""

import serial
import time
import pandas as pd
from tkinter import *
from tkinter import messagebox
from datetime import datetime
import threading
import os
import json

# Importar librerias para graficos y PDF
try:
    import matplotlib.pyplot as plt
    from matplotlib.backends.backend_pdf import PdfPages
    import matplotlib
    matplotlib.use('TkAgg')
    MATPLOTLIB_DISPONIBLE = True
except ImportError:
    MATPLOTLIB_DISPONIBLE = False
    print("Matplotlib no instalado - pip install matplotlib")

try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.chart import BarChart, Reference
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    from openpyxl.utils.dataframe import dataframe_to_rows
    OPENPYXL_DISPONIBLE = True
except ImportError:
    OPENPYXL_DISPONIBLE = False
    print("Openpyxl no instalado - pip install openpyxl")

# ---------------------------
# CONEXION ARDUINO
# ---------------------------

PUERTO_ARDUINO = "COM4"  # Cambiar segun tu puerto
BAUDRATE = 9600

try:
    arduino = serial.Serial(PUERTO_ARDUINO, BAUDRATE, timeout=1)
    time.sleep(2)
    arduino_conectado = True
except:
    print("Arduino no conectado - Modo simulacion activado")
    arduino = None
    arduino_conectado = False

# ---------------------------
# VARIABLES GLOBALES
# ---------------------------

corredores = []
resultados = []
historial_sesiones_jornada = []  # Historial de todas las sesiones de la jornada actual
distancia = 0
cantidad_corredores = 0
cronometro_activo = False
tiempo_cronometro = 0.0
corredor_posicion_x = 50
sesion_en_curso = False
numero_sesion = 1

# Archivos de datos
CARPETA_RESULTADOS = "resultados"
ARCHIVO_EXCEL = os.path.join(CARPETA_RESULTADOS, "cronometraje_historial.xlsx")
ARCHIVO_PDF = os.path.join(CARPETA_RESULTADOS, "cronometraje_reporte.pdf")
ARCHIVO_HISTORIAL = os.path.join(CARPETA_RESULTADOS, "historial.json")

# Simbolos de medallas (caracteres pequenos para no desalinear columnas)
MEDALLA_ORO = "*"      # Oro: asterisco dorado
MEDALLA_PLATA = "+"    # Plata: cruz
MEDALLA_BRONCE = "-"   # Bronce: guion

# ---------------------------
# LECTURA ARDUINO
# ---------------------------

def leer_arduino():
    if arduino is None:
        return None
    try:
        if arduino.in_waiting > 0:
            linea = arduino.readline().decode().strip()
            return linea
    except:
        pass
    return None

def enviar_comando(comando):
    if arduino:
        try:
            arduino.write(f"{comando}\n".encode())
            time.sleep(0.05)
        except:
            pass

# ---------------------------
# SEMAFORO SINCRONIZADO
# ---------------------------

def semaforo_rojo():
    canvas_semaforo.itemconfig(rojo, fill="red")
    canvas_semaforo.itemconfig(amarillo, fill="grey")
    canvas_semaforo.itemconfig(verde, fill="grey")
    enviar_comando("ROJO")
    root.update()

def semaforo_amarillo():
    canvas_semaforo.itemconfig(rojo, fill="grey")
    canvas_semaforo.itemconfig(amarillo, fill="yellow")
    canvas_semaforo.itemconfig(verde, fill="grey")
    enviar_comando("AMARILLO")
    root.update()

def semaforo_verde():
    canvas_semaforo.itemconfig(rojo, fill="grey")
    canvas_semaforo.itemconfig(amarillo, fill="grey")
    canvas_semaforo.itemconfig(verde, fill="lime")
    enviar_comando("VERDE")
    root.update()

def semaforo_apagar():
    canvas_semaforo.itemconfig(rojo, fill="grey")
    canvas_semaforo.itemconfig(amarillo, fill="grey")
    canvas_semaforo.itemconfig(verde, fill="grey")
    enviar_comando("APAGAR")
    root.update()

# ---------------------------
# CRONOMETRO EN TIEMPO REAL
# ---------------------------

def actualizar_cronometro():
    global tiempo_cronometro
    
    if cronometro_activo:
        tiempo_cronometro += 0.01
        
        minutos = int(tiempo_cronometro // 60)
        segundos = int(tiempo_cronometro % 60)
        centesimas = int((tiempo_cronometro * 100) % 100)
        
        lbl_cronometro["text"] = f"{minutos:02d}:{segundos:02d}.{centesimas:02d}"
        
        actualizar_animacion_corredor()
        
        root.after(10, actualizar_cronometro)

def iniciar_cronometro():
    global cronometro_activo, tiempo_cronometro
    tiempo_cronometro = 0.0
    cronometro_activo = True
    lbl_cronometro["fg"] = "#00ff00"
    actualizar_cronometro()

def detener_cronometro():
    global cronometro_activo
    cronometro_activo = False
    lbl_cronometro["fg"] = "#ff6600"

def resetear_cronometro():
    global tiempo_cronometro
    tiempo_cronometro = 0.0
    lbl_cronometro["text"] = "00:00.00"
    lbl_cronometro["fg"] = "white"

# ---------------------------
# ANIMACION DEL CORREDOR
# ---------------------------

# Variables para sincronizar animacion con tiempo real
tiempo_carrera_real = 0.0
velocidad_estimada_actual = 5.0  # Velocidad estimada en m/s (se ajusta segun historial)
pos_salida = 40
pos_meta = 410

def calcular_velocidad_estimada():
    """Calcula la velocidad estimada basada en el historial de la sesion actual"""
    global velocidad_estimada_actual
    
    if resultados:
        # Usar el promedio de velocidades de los corredores anteriores de esta sesion
        velocidades = [r['Velocidad (m/s)'] for r in resultados]
        velocidad_estimada_actual = sum(velocidades) / len(velocidades)
    elif historial_sesiones_jornada:
        # Usar el promedio del historial de la jornada
        velocidades = [r['Velocidad (m/s)'] for r in historial_sesiones_jornada]
        velocidad_estimada_actual = sum(velocidades) / len(velocidades)
    else:
        # Valor por defecto basado en la distancia
        # Distancias cortas (< 100m) suelen tener velocidades mas altas
        if distancia <= 100:
            velocidad_estimada_actual = 8.0  # ~8 m/s para sprints
        elif distancia <= 400:
            velocidad_estimada_actual = 6.0  # ~6 m/s para distancias medias
        else:
            velocidad_estimada_actual = 4.0  # ~4 m/s para distancias largas

def resetear_animacion():
    global corredor_posicion_x
    corredor_posicion_x = pos_salida
    canvas_pista.coords(corredor_sprite, pos_salida, 35)
    canvas_pista.itemconfig(txt_salida, fill="#00ff00")
    canvas_pista.itemconfig(txt_meta, fill="white")
    # Calcular velocidad estimada para este corredor
    calcular_velocidad_estimada()
    root.update()

def actualizar_animacion_corredor():
    global corredor_posicion_x, tiempo_carrera_real
    
    # Calcular la distancia recorrida basada en la velocidad estimada y el tiempo actual
    distancia_recorrida = velocidad_estimada_actual * tiempo_cronometro
    
    # Calcular progreso como porcentaje de la distancia total
    # Max 95% para que la animacion no llegue antes que el corredor real
    progreso = min(distancia_recorrida / distancia, 0.95) if distancia > 0 else 0
    
    # Interpolar posicion entre salida y meta
    nueva_pos = pos_salida + (pos_meta - pos_salida) * progreso
    
    corredor_posicion_x = nueva_pos
    canvas_pista.coords(corredor_sprite, corredor_posicion_x, 35)
    
    root.update()

def animacion_llegada():
    # Mover corredor exactamente a la meta
    canvas_pista.coords(corredor_sprite, pos_meta, 35)
    canvas_pista.itemconfig(txt_meta, fill="#00ff00")
    
    for _ in range(5):
        canvas_pista.itemconfig(txt_meta, fill="#ff6600")
        root.update()
        time.sleep(0.1)
        canvas_pista.itemconfig(txt_meta, fill="#00ff00")
        root.update()
        time.sleep(0.1)

# ---------------------------
# CUENTA REGRESIVA SINCRONIZADA
# ---------------------------

def cuenta_regresiva():
    # PREPARADO - Luz Roja
    semaforo_rojo()
    lbl_cuenta["text"] = "PREPARADO"
    lbl_cuenta["fg"] = "red"
    lbl_cuenta["font"] = ("Arial", 48, "bold")
    root.update()
    time.sleep(2)
    
    # LISTO - Luz Amarilla
    semaforo_amarillo()
    lbl_cuenta["text"] = "LISTO"
    lbl_cuenta["fg"] = "yellow"
    root.update()
    time.sleep(2)
    
    # Cuenta regresiva numerica
    lbl_cuenta["font"] = ("Arial", 80, "bold")
    for i in ["3", "2", "1"]:
        lbl_cuenta["text"] = i
        lbl_cuenta["fg"] = "white"
        root.update()
        time.sleep(1)
    
    # YA! - Luz Verde
    semaforo_verde()
    lbl_cuenta["text"] = "YA!"
    lbl_cuenta["fg"] = "lime"
    root.update()
    time.sleep(0.5)
    
    lbl_cuenta["text"] = ""
    lbl_cuenta["font"] = ("Arial", 48, "bold")

# ---------------------------
# CARGAR HISTORIAL
# ---------------------------

def cargar_numero_sesion():
    global numero_sesion
    if os.path.exists(ARCHIVO_HISTORIAL):
        try:
            with open(ARCHIVO_HISTORIAL, 'r') as f:
                data = json.load(f)
                numero_sesion = data.get('ultima_sesion', 0) + 1
        except:
            numero_sesion = 1
    else:
        numero_sesion = 1

def guardar_numero_sesion():
    if not os.path.exists(CARPETA_RESULTADOS):
        os.makedirs(CARPETA_RESULTADOS)
    with open(ARCHIVO_HISTORIAL, 'w') as f:
        json.dump({'ultima_sesion': numero_sesion}, f)

def cargar_historial_excel():
    """Carga el historial existente del archivo Excel"""
    if os.path.exists(ARCHIVO_EXCEL):
        try:
            df = pd.read_excel(ARCHIVO_EXCEL, sheet_name='Historial', skiprows=2)
            # Verificar que las columnas necesarias existan
            columnas_requeridas = ['Fecha', 'Hora', 'Sesion', 'Posicion', 'Corredor', 
                                   'Distancia (m)', 'Tiempo (s)', 'Velocidad (m/s)', 'Velocidad (km/h)']
            
            # Filtrar solo registros validos (que tengan todos los campos)
            registros = []
            for record in df.to_dict('records'):
                # Verificar que el registro tenga datos validos
                if pd.notna(record.get('Corredor')) and pd.notna(record.get('Tiempo (s)')):
                    # Asegurar que los campos numericos sean del tipo correcto
                    registro_limpio = {
                        'Fecha': str(record.get('Fecha', '')),
                        'Hora': str(record.get('Hora', '')),
                        'Sesion': int(record.get('Sesion', 0)) if pd.notna(record.get('Sesion')) else 0,
                        'Posicion': int(record.get('Posicion', 0)) if pd.notna(record.get('Posicion')) else 0,
                        'Corredor': str(record.get('Corredor', '')),
                        'Distancia (m)': float(record.get('Distancia (m)', 0)) if pd.notna(record.get('Distancia (m)')) else 0,
                        'Tiempo (s)': float(record.get('Tiempo (s)', 0)) if pd.notna(record.get('Tiempo (s)')) else 0,
                        'Velocidad (m/s)': float(record.get('Velocidad (m/s)', 0)) if pd.notna(record.get('Velocidad (m/s)')) else 0,
                        'Velocidad (km/h)': float(record.get('Velocidad (km/h)', 0)) if pd.notna(record.get('Velocidad (km/h)')) else 0
                    }
                    registros.append(registro_limpio)
            return registros
        except Exception as e:
            print(f"Error al cargar historial Excel: {e}")
            return []
    return []

# ---------------------------
# VERIFICAR ARCHIVOS ABIERTOS
# ---------------------------

def archivo_esta_abierto(ruta_archivo):
    """Verifica si un archivo esta abierto por otra aplicacion"""
    if not os.path.exists(ruta_archivo):
        return False
    try:
        # Intentar abrir el archivo en modo exclusivo
        with open(ruta_archivo, 'a') as f:
            pass
        return False
    except IOError:
        return True
    except PermissionError:
        return True

def verificar_archivos_disponibles():
    """Verifica si los archivos Excel y PDF estan disponibles para escritura"""
    archivos_bloqueados = []
    
    if os.path.exists(ARCHIVO_EXCEL) and archivo_esta_abierto(ARCHIVO_EXCEL):
        archivos_bloqueados.append("Excel (cronometraje_historial.xlsx)")
    
    if os.path.exists(ARCHIVO_PDF) and archivo_esta_abierto(ARCHIVO_PDF):
        archivos_bloqueados.append("PDF (cronometraje_reporte.pdf)")
    
    return archivos_bloqueados

# ---------------------------
# CONFIGURAR SESION
# ---------------------------

def configurar_sesion():
    global distancia, cantidad_corredores

    # Validar distancia
    dist_str = entry_distancia.get().strip()
    if not dist_str:
        estado["text"] = "Error: Ingrese la distancia en metros"
        estado["fg"] = "red"
        entry_distancia.focus_set()
        return
    
    try:
        distancia = float(dist_str)
        if distancia <= 0:
            estado["text"] = "Error: La distancia debe ser mayor a 0"
            estado["fg"] = "red"
            entry_distancia.delete(0, END)
            entry_distancia.focus_set()
            return
        if distancia > 10000:
            estado["text"] = "Error: Distancia maxima 10000 metros"
            estado["fg"] = "red"
            return
    except ValueError:
        estado["text"] = "Error: Distancia debe ser un numero (ej: 100)"
        estado["fg"] = "red"
        entry_distancia.delete(0, END)
        entry_distancia.focus_set()
        return

    # Validar cantidad de corredores
    cant_str = entry_cantidad.get().strip()
    if not cant_str:
        estado["text"] = "Error: Ingrese la cantidad de corredores"
        estado["fg"] = "red"
        entry_cantidad.focus_set()
        return
    
    try:
        cantidad_corredores = int(cant_str)
        if cantidad_corredores <= 0:
            estado["text"] = "Error: Debe haber al menos 1 corredor"
            estado["fg"] = "red"
            entry_cantidad.delete(0, END)
            entry_cantidad.focus_set()
            return
        if cantidad_corredores > 50:
            estado["text"] = "Error: Maximo 50 corredores por sesion"
            estado["fg"] = "red"
            return
    except ValueError:
        estado["text"] = "Error: Cantidad debe ser un numero entero (ej: 5)"
        estado["fg"] = "red"
        entry_cantidad.delete(0, END)
        entry_cantidad.focus_set()
        return

    estado["text"] = f"Sesion #{numero_sesion} configurada: {distancia}m, {cantidad_corredores} corredor(es)"
    estado["fg"] = "lime"
    
    lbl_corredor["text"] = f"Ingrese los {cantidad_corredores} corredor(es)"
    
    corredores.clear()
    resultados.clear()
    lista_corredores.delete(0, END)

    frame_corredores.pack(pady=5, fill=X, padx=5)
    entry_nombre.focus_set()
    
    # Ocultar boton INICIAR hasta que se registren todos los corredores
    btn_iniciar.pack_forget()
    btn_cerrar_sesion.pack_forget()
    
    root.update()

# ---------------------------
# AGREGAR CORREDOR
# ---------------------------

def validar_nombre(nombre):
    """Valida que el nombre sea un texto valido (no numeros puros ni caracteres especiales)"""
    if not nombre:
        return False, "Ingrese un nombre"
    
    # Verificar que no sea solo numeros
    if nombre.isdigit():
        return False, "El nombre no puede ser solo numeros"
    
    # Verificar longitud minima
    if len(nombre) < 2:
        return False, "El nombre debe tener al menos 2 caracteres"
    
    # Verificar longitud maxima
    if len(nombre) > 30:
        return False, "El nombre no puede exceder 30 caracteres"
    
    # Verificar que contenga al menos una letra
    if not any(c.isalpha() for c in nombre):
        return False, "El nombre debe contener letras"
    
    # Verificar caracteres permitidos (letras, espacios, tildes)
    caracteres_validos = set("abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789 ñÑáéíóúÁÉÍÓÚüÜ.-")
    if not all(c in caracteres_validos for c in nombre):
        return False, "El nombre contiene caracteres no permitidos"
    
    return True, ""

def agregar_corredor():
    nombre = entry_nombre.get().strip()

    # Validar el nombre
    es_valido, mensaje_error = validar_nombre(nombre)
    if not es_valido:
        estado["text"] = f"Error: {mensaje_error}"
        estado["fg"] = "orange"
        entry_nombre.focus_set()
        return

    if len(corredores) >= cantidad_corredores:
        estado["text"] = "Ya ingreso todos los corredores"
        estado["fg"] = "orange"
        return
    
    # Verificar nombre duplicado
    if nombre.lower() in [c.lower() for c in corredores]:
        estado["text"] = f"Error: '{nombre}' ya esta registrado"
        estado["fg"] = "orange"
        entry_nombre.delete(0, END)
        entry_nombre.focus_set()
        return

    corredores.append(nombre)
    lista_corredores.insert(END, f"  {len(corredores)}. {nombre}")
    lista_corredores.see(END)  # Auto-scroll para mostrar el ultimo agregado
    entry_nombre.delete(0, END)
    
    restantes = cantidad_corredores - len(corredores)
    if restantes > 0:
        estado["text"] = f"{nombre} agregado. Faltan {restantes} corredor(es)"
        estado["fg"] = "lime"
        # Mantener boton oculto hasta completar todos
        btn_iniciar.pack_forget()
        btn_cerrar_sesion.pack_forget()
    else:
        estado["text"] = f"Todos registrados! Presione INICIAR CARRERA"
        estado["fg"] = "lime"
        btn_iniciar["bg"] = "#22c55e"
        # Mostrar botones debajo de la pista cuando todos esten registrados
        btn_iniciar.pack(pady=10, ipady=10)
        btn_cerrar_sesion.pack(pady=5)

# ---------------------------
# ACTUALIZAR TABLA CON MEDALLAS Y LINEAS
# ---------------------------

def formatear_tiempo(segundos):
    """Convierte segundos a formato MM:SS.cc"""
    minutos = int(segundos // 60)
    segs = int(segundos % 60)
    centesimas = int((segundos * 100) % 100)
    return f"{minutos:02d}:{segs:02d}.{centesimas:02d}"

def obtener_medalla(posicion):
    """Retorna el simbolo de medalla segun la posicion (1 caracter para no desalinear)"""
    if posicion == 1:
        return MEDALLA_ORO
    elif posicion == 2:
        return MEDALLA_PLATA
    elif posicion == 3:
        return MEDALLA_BRONCE
    return " "

def actualizar_tabla():
    """Actualiza la tabla con la sesion actual y el historial de la jornada"""
    tabla_posiciones.delete(1.0, END)
    
    # Titulo de la sesion actual
    titulo_sesion = f"  SESION ACTUAL #{numero_sesion} - {distancia}m"
    tabla_posiciones.insert(END, "=" * 50 + "\n", "separador_doble")
    tabla_posiciones.insert(END, titulo_sesion + "\n", "titulo_sesion")
    tabla_posiciones.insert(END, "=" * 50 + "\n", "separador_doble")
    
    # Encabezado con columnas usando espacios fijos (alineacion precisa)
    encabezado = " #  M  CORREDOR      TIEMPO     m/s   km/h\n"
    tabla_posiciones.insert(END, encabezado, "header")
    tabla_posiciones.insert(END, "-" * 45 + "\n", "separador")
    
    if resultados:
        resultados_ordenados = sorted(resultados, key=lambda x: x['Tiempo (s)'])
        
        for i, r in enumerate(resultados_ordenados, 1):
            medalla = obtener_medalla(i)
            nombre = r['Corredor'][:10].ljust(10)
            tiempo_formateado = formatear_tiempo(r['Tiempo (s)'])
            vel_ms = f"{r['Velocidad (m/s)']:.2f}".rjust(5)
            vel_kmh = f"{r['Velocidad (km/h)']:.2f}".rjust(5)
            
            # Formato: # (2) + espacio + medalla (1) + espacio + nombre (10) + espacio + tiempo (8) + espacio + m/s (5) + espacio + km/h (5)
            fila = f"{i:>2}  {medalla}  {nombre}  {tiempo_formateado}  {vel_ms} {vel_kmh}\n"
            
            if i == 1:
                tabla_posiciones.insert(END, fila, "oro")
            elif i == 2:
                tabla_posiciones.insert(END, fila, "plata")
            elif i == 3:
                tabla_posiciones.insert(END, fila, "bronce")
            else:
                tabla_posiciones.insert(END, fila)
        
        tabla_posiciones.insert(END, "-" * 45 + "\n", "separador")
    else:
        tabla_posiciones.insert(END, "   Esperando corredores...\n", "espera")
        tabla_posiciones.insert(END, "-" * 45 + "\n", "separador")
    
    # Mostrar historial de sesiones anteriores de la jornada
    if historial_sesiones_jornada:
        tabla_posiciones.insert(END, "\n", "espacio")
        tabla_posiciones.insert(END, "=" * 50 + "\n", "separador_doble")
        tabla_posiciones.insert(END, "  HISTORIAL DE LA JORNADA\n", "titulo_historial")
        tabla_posiciones.insert(END, "=" * 50 + "\n", "separador_doble")
        
        # Agrupar por sesion (de mas reciente a mas antigua)
        sesiones_agrupadas = {}
        for reg in historial_sesiones_jornada:
            sesion = reg['Sesion']
            if sesion not in sesiones_agrupadas:
                sesiones_agrupadas[sesion] = {
                    'distancia': reg['Distancia (m)'],
                    'resultados': []
                }
            sesiones_agrupadas[sesion]['resultados'].append(reg)
        
        # Ordenar sesiones de mas reciente a mas antigua
        for sesion_num in sorted(sesiones_agrupadas.keys(), reverse=True):
            sesion_data = sesiones_agrupadas[sesion_num]
            
            tabla_posiciones.insert(END, f"\n Sesion #{sesion_num} ({sesion_data['distancia']}m)\n", "subtitulo_sesion")
            tabla_posiciones.insert(END, " #  M  CORREDOR      TIEMPO     m/s   km/h\n", "header_mini")
            tabla_posiciones.insert(END, "-" * 45 + "\n", "separador")
            
            # Ordenar resultados por tiempo
            resultados_sesion = sorted(sesion_data['resultados'], key=lambda x: x['Tiempo (s)'])
            
            for i, r in enumerate(resultados_sesion, 1):
                medalla = obtener_medalla(i)
                nombre = r['Corredor'][:10].ljust(10)
                tiempo_formateado = formatear_tiempo(r['Tiempo (s)'])
                vel_ms = f"{r['Velocidad (m/s)']:.2f}".rjust(5)
                vel_kmh = f"{r['Velocidad (km/h)']:.2f}".rjust(5)
                
                fila = f"{i:>2}  {medalla}  {nombre}  {tiempo_formateado}  {vel_ms} {vel_kmh}\n"
                
                if i == 1:
                    tabla_posiciones.insert(END, fila, "oro_hist")
                elif i == 2:
                    tabla_posiciones.insert(END, fila, "plata_hist")
                elif i == 3:
                    tabla_posiciones.insert(END, fila, "bronce_hist")
                else:
                    tabla_posiciones.insert(END, fila, "hist_normal")
            
            tabla_posiciones.insert(END, "-" * 45 + "\n", "separador")
    
    # Hacer scroll al inicio para mostrar la sesion actual
    tabla_posiciones.see("1.0")

# ---------------------------
# EXPORTAR A EXCEL CON HISTORIAL
# ---------------------------

def exportar_excel_historial():
    if not OPENPYXL_DISPONIBLE:
        print("Openpyxl no disponible para exportar Excel")
        return False, "Openpyxl no instalado"
    
    if not resultados:
        return False, "No hay resultados para exportar"
    
    if not os.path.exists(CARPETA_RESULTADOS):
        os.makedirs(CARPETA_RESULTADOS)
    
    # Verificar si el archivo esta abierto
    if archivo_esta_abierto(ARCHIVO_EXCEL):
        return False, "El archivo Excel esta abierto. Por favor cierrelo e intente nuevamente."
    
    try:
        fecha_hora = datetime.now()
        fecha_str = fecha_hora.strftime('%Y-%m-%d')
        hora_str = fecha_hora.strftime('%H:%M:%S')
        
        # Preparar datos de la sesion actual con fecha/hora
        datos_sesion = []
        resultados_ordenados = sorted(resultados, key=lambda x: x['Tiempo (s)'])
        
        for i, r in enumerate(resultados_ordenados, 1):
            datos_sesion.append({
                'Fecha': fecha_str,
                'Hora': hora_str,
                'Sesion': numero_sesion,
                'Posicion': i,
                'Corredor': r['Corredor'],
                'Distancia (m)': distancia,
                'Tiempo (s)': round(r['Tiempo (s)'], 3),
                'Velocidad (m/s)': round(r['Velocidad (m/s)'], 2),
                'Velocidad (km/h)': round(r['Velocidad (km/h)'], 2)
            })
        
        # Cargar historial existente o crear nuevo
        historial_existente = cargar_historial_excel()
        historial_completo = historial_existente + datos_sesion
        
        # Crear nuevo workbook
        wb = Workbook()
        
        # Estilos
        header_font = Font(bold=True, color="FFFFFF", size=11)
        header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
        oro_fill = PatternFill(start_color="FFD700", end_color="FFD700", fill_type="solid")
        plata_fill = PatternFill(start_color="C0C0C0", end_color="C0C0C0", fill_type="solid")
        bronce_fill = PatternFill(start_color="CD7F32", end_color="CD7F32", fill_type="solid")
        border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        # ==========================================
        # HOJA 1: HISTORIAL COMPLETO
        # ==========================================
        ws_historial = wb.active
        ws_historial.title = "Historial"
        
        ws_historial.merge_cells('A1:I1')
        ws_historial['A1'] = "HISTORIAL COMPLETO DE CRONOMETRAJE"
        ws_historial['A1'].font = Font(bold=True, size=16, color="1F4E79")
        ws_historial['A1'].alignment = Alignment(horizontal='center')
        
        # Encabezados
        headers = ['Fecha', 'Hora', 'Sesion', 'Posicion', 'Corredor', 'Distancia (m)', 'Tiempo (s)', 'Velocidad (m/s)', 'Velocidad (km/h)']
        for col, header in enumerate(headers, 1):
            cell = ws_historial.cell(row=3, column=col, value=header)
            cell.font = header_font
            cell.fill = header_fill
            cell.border = border
            cell.alignment = Alignment(horizontal='center')
        
        # Ordenar historial por fecha, sesion y tiempo
        historial_ordenado = sorted(historial_completo, key=lambda x: (x['Fecha'], x['Sesion'], x['Tiempo (s)']))
        
        for row_idx, registro in enumerate(historial_ordenado, 4):
            ws_historial.cell(row=row_idx, column=1, value=registro['Fecha']).border = border
            ws_historial.cell(row=row_idx, column=2, value=registro['Hora']).border = border
            ws_historial.cell(row=row_idx, column=3, value=registro['Sesion']).border = border
            cell_pos = ws_historial.cell(row=row_idx, column=4, value=registro['Posicion'])
            cell_pos.border = border
            ws_historial.cell(row=row_idx, column=5, value=registro['Corredor']).border = border
            ws_historial.cell(row=row_idx, column=6, value=registro['Distancia (m)']).border = border
            ws_historial.cell(row=row_idx, column=7, value=registro['Tiempo (s)']).border = border
            ws_historial.cell(row=row_idx, column=8, value=registro['Velocidad (m/s)']).border = border
            ws_historial.cell(row=row_idx, column=9, value=registro['Velocidad (km/h)']).border = border
            
            # Colorear por posicion
            if registro['Posicion'] == 1:
                cell_pos.fill = oro_fill
            elif registro['Posicion'] == 2:
                cell_pos.fill = plata_fill
            elif registro['Posicion'] == 3:
                cell_pos.fill = bronce_fill
        
        # Ajustar anchos
        ws_historial.column_dimensions['A'].width = 12
        ws_historial.column_dimensions['B'].width = 10
        ws_historial.column_dimensions['C'].width = 8
        ws_historial.column_dimensions['D'].width = 10
        ws_historial.column_dimensions['E'].width = 18
        ws_historial.column_dimensions['F'].width = 14
        ws_historial.column_dimensions['G'].width = 12
        ws_historial.column_dimensions['H'].width = 16
        ws_historial.column_dimensions['I'].width = 16
        
        # ==========================================
        # HOJA 2: SESION ACTUAL
        # ==========================================
        ws_actual = wb.create_sheet("Sesion Actual")
        
        ws_actual.merge_cells('A1:E1')
        ws_actual['A1'] = f"SESION #{numero_sesion} - {fecha_str} {hora_str}"
        ws_actual['A1'].font = Font(bold=True, size=14, color="1F4E79")
        ws_actual['A1'].alignment = Alignment(horizontal='center')
        
        ws_actual['A3'] = f"Distancia: {distancia} metros"
        ws_actual['A4'] = f"Participantes: {len(resultados)}"
        
        headers_actual = ['Posicion', 'Corredor', 'Tiempo (s)', 'Velocidad (m/s)', 'Velocidad (km/h)']
        for col, header in enumerate(headers_actual, 1):
            cell = ws_actual.cell(row=6, column=col, value=header)
            cell.font = header_font
            cell.fill = header_fill
            cell.border = border
            cell.alignment = Alignment(horizontal='center')
        
        for row_idx, r in enumerate(resultados_ordenados, 7):
            pos = row_idx - 6
            cell_pos = ws_actual.cell(row=row_idx, column=1, value=pos)
            cell_pos.border = border
            ws_actual.cell(row=row_idx, column=2, value=r['Corredor']).border = border
            ws_actual.cell(row=row_idx, column=3, value=round(r['Tiempo (s)'], 3)).border = border
            ws_actual.cell(row=row_idx, column=4, value=round(r['Velocidad (m/s)'], 2)).border = border
            ws_actual.cell(row=row_idx, column=5, value=round(r['Velocidad (km/h)'], 2)).border = border
            
            if pos == 1:
                cell_pos.fill = oro_fill
            elif pos == 2:
                cell_pos.fill = plata_fill
            elif pos == 3:
                cell_pos.fill = bronce_fill
        
        ws_actual.column_dimensions['A'].width = 10
        ws_actual.column_dimensions['B'].width = 20
        ws_actual.column_dimensions['C'].width = 14
        ws_actual.column_dimensions['D'].width = 16
        ws_actual.column_dimensions['E'].width = 16
        
        # Grafico de la sesion actual
        if len(resultados) > 0:
            chart = BarChart()
            chart.type = "col"
            chart.style = 10
            chart.title = "Tiempos - Sesion Actual"
            chart.y_axis.title = "Tiempo (s)"
            chart.x_axis.title = "Corredor"
            
            data = Reference(ws_actual, min_col=3, min_row=6, max_row=6+len(resultados), max_col=3)
            cats = Reference(ws_actual, min_col=2, min_row=7, max_row=6+len(resultados))
            chart.add_data(data, titles_from_data=True)
            chart.set_categories(cats)
            chart.shape = 4
            chart.width = 15
            chart.height = 10
            
            ws_actual.add_chart(chart, "G6")
        
        # ==========================================
        # HOJA 3: GRAFICOS HISTORIAL
        # ==========================================
        ws_graficos = wb.create_sheet("Graficos Historial")
        
        ws_graficos.merge_cells('A1:F1')
        ws_graficos['A1'] = "ESTADISTICAS DEL HISTORIAL"
        ws_graficos['A1'].font = Font(bold=True, size=14, color="1F4E79")
        ws_graficos['A1'].alignment = Alignment(horizontal='center')
        
        # Resumen por sesion
        ws_graficos['A3'] = "Resumen por Sesion"
        ws_graficos['A3'].font = Font(bold=True, size=12)
        
        headers_resumen = ['Sesion', 'Fecha', 'Mejor Tiempo', 'Ganador', 'Participantes']
        for col, header in enumerate(headers_resumen, 1):
            cell = ws_graficos.cell(row=5, column=col, value=header)
            cell.font = header_font
            cell.fill = header_fill
            cell.border = border
        
        # Agrupar por sesion
        sesiones_unicas = {}
        for reg in historial_completo:
            sesion = reg['Sesion']
            if sesion not in sesiones_unicas:
                sesiones_unicas[sesion] = {
                    'fecha': reg['Fecha'],
                    'mejor_tiempo': reg['Tiempo (s)'],
                    'ganador': reg['Corredor'] if reg['Posicion'] == 1 else '',
                    'participantes': 1
                }
            else:
                sesiones_unicas[sesion]['participantes'] += 1
                if reg['Posicion'] == 1:
                    sesiones_unicas[sesion]['ganador'] = reg['Corredor']
                    sesiones_unicas[sesion]['mejor_tiempo'] = reg['Tiempo (s)']
        
        row_idx = 6
        for sesion_num in sorted(sesiones_unicas.keys()):
            info = sesiones_unicas[sesion_num]
            ws_graficos.cell(row=row_idx, column=1, value=sesion_num).border = border
            ws_graficos.cell(row=row_idx, column=2, value=info['fecha']).border = border
            ws_graficos.cell(row=row_idx, column=3, value=info['mejor_tiempo']).border = border
            ws_graficos.cell(row=row_idx, column=4, value=info['ganador']).border = border
            ws_graficos.cell(row=row_idx, column=5, value=info['participantes']).border = border
            row_idx += 1
        
        # Grafico de mejores tiempos por sesion
        if len(sesiones_unicas) > 1:
            chart_hist = BarChart()
            chart_hist.type = "col"
            chart_hist.style = 10
            chart_hist.title = "Mejores Tiempos por Sesion"
            chart_hist.y_axis.title = "Tiempo (s)"
            chart_hist.x_axis.title = "Sesion"
            
            data_hist = Reference(ws_graficos, min_col=3, min_row=5, max_row=5+len(sesiones_unicas), max_col=3)
            cats_hist = Reference(ws_graficos, min_col=1, min_row=6, max_row=5+len(sesiones_unicas))
            chart_hist.add_data(data_hist, titles_from_data=True)
            chart_hist.set_categories(cats_hist)
            chart_hist.width = 15
            chart_hist.height = 10
            
            ws_graficos.add_chart(chart_hist, "G5")
        
        ws_graficos.column_dimensions['A'].width = 10
        ws_graficos.column_dimensions['B'].width = 12
        ws_graficos.column_dimensions['C'].width = 14
        ws_graficos.column_dimensions['D'].width = 18
        ws_graficos.column_dimensions['E'].width = 14
        
        # Ranking general (mejores tiempos de todas las sesiones)
        ranking_row = row_idx + 3
        ws_graficos.cell(row=ranking_row, column=1, value="RANKING GENERAL - Mejores Tiempos")
        ws_graficos.cell(row=ranking_row, column=1).font = Font(bold=True, size=12)
        
        headers_ranking = ['Posicion', 'Corredor', 'Tiempo (s)', 'Sesion', 'Fecha']
        for col, header in enumerate(headers_ranking, 1):
            cell = ws_graficos.cell(row=ranking_row+2, column=col, value=header)
            cell.font = header_font
            cell.fill = header_fill
            cell.border = border
        
        # Ordenar todo el historial por mejor tiempo
        historial_por_tiempo = sorted(historial_completo, key=lambda x: x['Tiempo (s)'])
        
        for idx, reg in enumerate(historial_por_tiempo[:10], 1):  # Top 10
            row = ranking_row + 2 + idx
            cell_pos = ws_graficos.cell(row=row, column=1, value=idx)
            cell_pos.border = border
            ws_graficos.cell(row=row, column=2, value=reg['Corredor']).border = border
            ws_graficos.cell(row=row, column=3, value=reg['Tiempo (s)']).border = border
            ws_graficos.cell(row=row, column=4, value=reg['Sesion']).border = border
            ws_graficos.cell(row=row, column=5, value=reg['Fecha']).border = border
            
            if idx == 1:
                cell_pos.fill = oro_fill
            elif idx == 2:
                cell_pos.fill = plata_fill
            elif idx == 3:
                cell_pos.fill = bronce_fill
        
        wb.save(ARCHIVO_EXCEL)
        return True, "Excel guardado correctamente"
        
    except PermissionError:
        return False, "El archivo Excel esta abierto. Por favor cierrelo e intente nuevamente."
    except KeyError as e:
        print(f"Error de campo en Excel: {e}")
        # Continuar sin el campo problematico
        return True, "Excel guardado (algunos campos omitidos)"
    except Exception as e:
        print(f"Error al exportar Excel: {e}")
        import traceback
        traceback.print_exc()
        return False, f"Error interno al exportar Excel"

# ---------------------------
# EXPORTAR A PDF CON HISTORIAL
# ---------------------------

def exportar_pdf_historial():
    if not MATPLOTLIB_DISPONIBLE:
        print("Matplotlib no disponible para exportar PDF")
        return False, "Matplotlib no instalado"
    
    if not resultados:
        return False, "No hay resultados para exportar"
    
    if not os.path.exists(CARPETA_RESULTADOS):
        os.makedirs(CARPETA_RESULTADOS)
    
    # Verificar si el archivo esta abierto
    if archivo_esta_abierto(ARCHIVO_PDF):
        return False, "El archivo PDF esta abierto. Por favor cierrelo e intente nuevamente."
    
    try:
        fecha_hora = datetime.now()
        fecha_str = fecha_hora.strftime('%Y-%m-%d')
        hora_str = fecha_hora.strftime('%H:%M:%S')
        
        resultados_ordenados = sorted(resultados, key=lambda x: x['Tiempo (s)'])
        
        # Cargar historial para el PDF
        historial_completo = cargar_historial_excel()
        
        with PdfPages(ARCHIVO_PDF) as pdf:
            # ==========================================
            # PAGINA 1: SESION ACTUAL
            # ==========================================
            fig, ax = plt.subplots(figsize=(11, 8.5))
            ax.axis('off')
            
            fig.suptitle(f'SISTEMA DE CRONOMETRAJE DEPORTIVO\nSesion #{numero_sesion} - {fecha_str} {hora_str}', 
                        fontsize=18, fontweight='bold', y=0.95)
            
            info_text = f"Distancia: {distancia} metros | Participantes: {len(resultados)}"
            ax.text(0.5, 0.85, info_text, transform=ax.transAxes, fontsize=12,
                   ha='center', fontfamily='monospace')
            
            table_data = [['POS', 'CORREDOR', 'TIEMPO (s)', 'M/S', 'KM/H']]
            for i, r in enumerate(resultados_ordenados, 1):
                medalla = ""
                if i == 1:
                    medalla = " [ORO]"
                elif i == 2:
                    medalla = " [PLATA]"
                elif i == 3:
                    medalla = " [BRONCE]"
                
                table_data.append([
                    f"{i}.{medalla}",
                    r['Corredor'],
                    f"{r['Tiempo (s)']:.3f}",
                    f"{r['Velocidad (m/s)']:.2f}",
                    f"{r['Velocidad (km/h)']:.2f}"
                ])
            
            table = ax.table(cellText=table_data, loc='center', cellLoc='center',
                           colWidths=[0.15, 0.25, 0.15, 0.12, 0.12])
            table.auto_set_font_size(False)
            table.set_fontsize(12)
            table.scale(1.3, 2.0)
            
            for j in range(5):
                table[(0, j)].set_facecolor('#1F4E79')
                table[(0, j)].set_text_props(color='white', fontweight='bold')
            
            # Colores por posicion
            for i in range(1, len(resultados_ordenados) + 1):
                if i == 1:
                    table[(i, 0)].set_facecolor('#FFD700')
                elif i == 2:
                    table[(i, 0)].set_facecolor('#C0C0C0')
                elif i == 3:
                    table[(i, 0)].set_facecolor('#CD7F32')
            
            pdf.savefig(fig, bbox_inches='tight')
            plt.close(fig)
            
            # ==========================================
            # PAGINA 2: GRAFICO SESION ACTUAL
            # ==========================================
            fig, ax = plt.subplots(figsize=(11, 8.5))
            
            nombres = [r['Corredor'] for r in resultados_ordenados]
            tiempos = [r['Tiempo (s)'] for r in resultados_ordenados]
            
            colors = ['#FFD700' if i == 0 else '#C0C0C0' if i == 1 else '#CD7F32' if i == 2 else '#3498db' 
                     for i in range(len(tiempos))]
            
            bars = ax.bar(nombres, tiempos, color=colors, edgecolor='black', linewidth=2)
            ax.set_ylabel('Tiempo (segundos)', fontsize=14, fontweight='bold')
            ax.set_xlabel('Corredor', fontsize=14, fontweight='bold')
            ax.set_title(f'Tiempos - Sesion #{numero_sesion}', fontsize=16, fontweight='bold')
            
            for bar, tiempo in zip(bars, tiempos):
                ax.text(bar.get_x() + bar.get_width()/2, bar.get_height() + 0.1,
                       f'{tiempo:.3f}s', ha='center', va='bottom', fontsize=11, fontweight='bold')
            
            ax.grid(axis='y', alpha=0.3)
            plt.xticks(rotation=45, ha='right', fontsize=12)
            plt.tight_layout()
            
            pdf.savefig(fig, bbox_inches='tight')
            plt.close(fig)
            
            # ==========================================
            # PAGINA 3: HISTORIAL - RANKING GENERAL
            # ==========================================
            if historial_completo:
                fig, ax = plt.subplots(figsize=(11, 8.5))
                ax.axis('off')
                
                fig.suptitle('RANKING GENERAL - Mejores Tiempos de Todas las Sesiones', 
                            fontsize=16, fontweight='bold', y=0.95)
                
                # Ordenar por mejor tiempo
                historial_ordenado = sorted(historial_completo, key=lambda x: x['Tiempo (s)'])[:15]
                
                table_data = [['POS', 'CORREDOR', 'TIEMPO', 'SESION', 'FECHA']]
                for i, r in enumerate(historial_ordenado, 1):
                    medalla = ""
                    if i == 1:
                        medalla = " [ORO]"
                    elif i == 2:
                        medalla = " [PLATA]"
                    elif i == 3:
                        medalla = " [BRONCE]"
                    
                    table_data.append([
                        f"{i}.{medalla}",
                        r['Corredor'],
                        f"{r['Tiempo (s)']:.3f}s",
                        f"#{r['Sesion']}",
                        r['Fecha']
                    ])
                
                table = ax.table(cellText=table_data, loc='center', cellLoc='center',
                               colWidths=[0.15, 0.22, 0.15, 0.12, 0.15])
                table.auto_set_font_size(False)
                table.set_fontsize(11)
                table.scale(1.3, 1.8)
                
                for j in range(5):
                    table[(0, j)].set_facecolor('#1F4E79')
                    table[(0, j)].set_text_props(color='white', fontweight='bold')
                
                for i in range(1, min(4, len(historial_ordenado) + 1)):
                    if i == 1:
                        table[(i, 0)].set_facecolor('#FFD700')
                    elif i == 2:
                        table[(i, 0)].set_facecolor('#C0C0C0')
                    elif i == 3:
                        table[(i, 0)].set_facecolor('#CD7F32')
                
                pdf.savefig(fig, bbox_inches='tight')
                plt.close(fig)
            
            # ==========================================
            # PAGINA 4: ESTADISTICAS
            # ==========================================
            fig, ax = plt.subplots(figsize=(11, 8.5))
            ax.axis('off')
            
            fig.suptitle('ESTADISTICAS', fontsize=16, fontweight='bold', y=0.95)
            
            tiempos = [r['Tiempo (s)'] for r in resultados_ordenados]
            velocidades_ms = [r['Velocidad (m/s)'] for r in resultados_ordenados]
            velocidades_kmh = [r['Velocidad (km/h)'] for r in resultados_ordenados]
            
            stats_text = f"""
    SESION ACTUAL #{numero_sesion}
    {'='*50}
    
    TIEMPOS:
        Mejor tiempo:     {min(tiempos):.3f} segundos
        Peor tiempo:      {max(tiempos):.3f} segundos
        Tiempo promedio:  {sum(tiempos)/len(tiempos):.3f} segundos
    
    VELOCIDADES:
        Maxima:    {max(velocidades_ms):.2f} m/s  ({max(velocidades_kmh):.2f} km/h)
        Minima:    {min(velocidades_ms):.2f} m/s  ({min(velocidades_kmh):.2f} km/h)
        Promedio:  {sum(velocidades_ms)/len(velocidades_ms):.2f} m/s  ({sum(velocidades_kmh)/len(velocidades_kmh):.2f} km/h)
    
    {'='*50}
    GANADOR: {resultados_ordenados[0]['Corredor']}
    TIEMPO:  {resultados_ordenados[0]['Tiempo (s)']:.3f} segundos
    {'='*50}
    
    Total de sesiones registradas: {numero_sesion}
    Total de registros en historial: {len(historial_completo) + len(resultados)}
            """
            
            ax.text(0.1, 0.85, stats_text, transform=ax.transAxes, fontsize=13,
                   verticalalignment='top', fontfamily='monospace',
                   bbox=dict(boxstyle='round', facecolor='lightgray', alpha=0.5))
            
            pdf.savefig(fig, bbox_inches='tight')
            plt.close(fig)
        
        return True, "PDF guardado correctamente"
        
    except PermissionError:
        return False, "El archivo PDF esta abierto. Por favor cierrelo e intente nuevamente."
    except KeyError as e:
        print(f"Error de campo en PDF: {e}")
        return True, "PDF guardado (algunos campos omitidos)"
    except Exception as e:
        print(f"Error al exportar PDF: {e}")
        import traceback
        traceback.print_exc()
        return False, f"Error interno al exportar PDF"

# ---------------------------
# EXPORTAR RESULTADOS
# ---------------------------

def exportar_resultados():
    global numero_sesion, historial_sesiones_jornada
    
    if not resultados:
        return
    
    if not os.path.exists(CARPETA_RESULTADOS):
        os.makedirs(CARPETA_RESULTADOS)
    
    # Verificar archivos abiertos antes de exportar
    archivos_bloqueados = verificar_archivos_disponibles()
    
    if archivos_bloqueados:
        mensaje = f"No se pudieron guardar los reportes.\n\nArchivos abiertos:\n- " + "\n- ".join(archivos_bloqueados)
        mensaje += "\n\nPor favor cierre los archivos e intente nuevamente."
        messagebox.showwarning("Archivos Abiertos", mensaje)
        estado["text"] = "Error: Archivos abiertos. Cierre Excel/PDF e intente de nuevo."
        estado["fg"] = "orange"
        return False
    
    errores = []
    
    # Exportar Excel con historial
    exito_excel, msg_excel = exportar_excel_historial()
    if exito_excel:
        print(f"Excel actualizado: {ARCHIVO_EXCEL}")
    else:
        errores.append(f"Excel: {msg_excel}")
    
    # Exportar PDF con historial
    exito_pdf, msg_pdf = exportar_pdf_historial()
    if exito_pdf:
        print(f"PDF actualizado: {ARCHIVO_PDF}")
    else:
        errores.append(f"PDF: {msg_pdf}")
    
    # Guardar numero de sesion para la proxima vez
    guardar_numero_sesion()
    
    # Agregar resultados al historial de la jornada
    for i, r in enumerate(sorted(resultados, key=lambda x: x['Tiempo (s)']), 1):
        historial_sesiones_jornada.append({
            'Sesion': numero_sesion,
            'Posicion': i,
            'Corredor': r['Corredor'],
            'Distancia (m)': distancia,
            'Tiempo (s)': r['Tiempo (s)'],
            'Velocidad (m/s)': r['Velocidad (m/s)'],
            'Velocidad (km/h)': r['Velocidad (km/h)']
        })
    
    if errores:
        # Solo mostrar advertencia si no es por archivo abierto (ya se mostro antes)
        if not any("abierto" in e.lower() for e in errores):
            messagebox.showwarning("Advertencia", "Algunos archivos no se pudieron guardar:\n\n" + "\n".join(errores))
        estado["text"] = "Reportes guardados con advertencias"
        estado["fg"] = "orange"
    else:
        estado["text"] = f"Reportes guardados en '{CARPETA_RESULTADOS}'"
        estado["fg"] = "cyan"
    
    return len(errores) == 0

# ---------------------------
# CERRAR SESION ANTICIPADAMENTE
# ---------------------------

def cerrar_sesion_anticipada():
    global sesion_en_curso, numero_sesion
    
    if not resultados:
        # Si no hay resultados, solo limpiar y permitir nueva configuracion
        respuesta = messagebox.askyesno(
            "Cerrar Sesion",
            "No hay resultados registrados.\n\n¿Desea cancelar la sesion actual y configurar una nueva?"
        )
        if respuesta:
            limpiar_sesion_sin_guardar()
        return
    
    respuesta = messagebox.askyesno(
        "Cerrar Sesion",
        f"Hay {len(resultados)} corredor(es) con tiempo registrado.\n\n"
        f"¿Desea finalizar la sesion y guardar los resultados?\n\n"
        f"(Los corredores restantes no seran cronometrados)"
    )
    
    if respuesta:
        # Detener cronometro si esta activo
        detener_cronometro()
        semaforo_apagar()
        
        # Guardar resultados
        estado["text"] = "Cerrando sesion y guardando resultados..."
        estado["fg"] = "gold"
        root.update()
        
        # Actualizar tabla final
        actualizar_tabla()
        
        # Exportar resultados
        if exportar_resultados():
            messagebox.showinfo(
                "Sesion Cerrada",
                f"Sesion #{numero_sesion} finalizada.\n\n"
                f"Corredores registrados: {len(resultados)}\n"
                f"Resultados guardados en '{CARPETA_RESULTADOS}'"
            )
        
        # Incrementar numero de sesion
        numero_sesion += 1
        
        # Limpiar para nueva sesion
        sesion_en_curso = False
        corredores.clear()
        resultados.clear()
        lista_corredores.delete(0, END)
        
        # Ocultar frame de corredores y botones
        frame_corredores.pack_forget()
        btn_iniciar.pack_forget()
        btn_cerrar_sesion.pack_forget()
        
        # Resetear interfaz
        resetear_cronometro()
        resetear_animacion()
        lbl_corredor["text"] = "Esperando configuracion..."
        lbl_cuenta["text"] = ""
        estado["text"] = f"Sesion cerrada. Configure nueva sesion (#{numero_sesion})"
        estado["fg"] = "lime"
        estado_arduino["text"] = f"{'[OK] Arduino conectado' if arduino_conectado else '[!] Modo simulacion (sin Arduino)'} | Sesion #{numero_sesion}"
        
        # Actualizar tabla para mostrar historial
        actualizar_tabla()
        
        btn_iniciar["state"] = NORMAL
        btn_iniciar["bg"] = "#ff7a00"

def limpiar_sesion_sin_guardar():
    """Limpia la sesion sin guardar resultados"""
    global sesion_en_curso
    
    sesion_en_curso = False
    corredores.clear()
    resultados.clear()
    lista_corredores.delete(0, END)
    
    frame_corredores.pack_forget()
    btn_iniciar.pack_forget()
    btn_cerrar_sesion.pack_forget()
    
    resetear_cronometro()
    resetear_animacion()
    lbl_corredor["text"] = "Esperando configuracion..."
    lbl_cuenta["text"] = ""
    estado["text"] = f"Sesion cancelada. Configure nueva sesion (#{numero_sesion})"
    estado["fg"] = "lime"
    
    btn_iniciar["state"] = NORMAL
    btn_iniciar["bg"] = "#ff7a00"

# ---------------------------
# NUEVA JORNADA (Limpiar memoria, mantener archivos)
# ---------------------------

def nueva_jornada():
    """Limpia la memoria para iniciar una nueva jornada. Los archivos Excel/PDF se mantienen."""
    global historial_sesiones_jornada, numero_sesion, sesion_en_curso, distancia, cantidad_corredores
    
    mensaje = "¿Desea iniciar una NUEVA JORNADA?\n\n"
    mensaje += "Esto limpiara:\n"
    mensaje += "- La tabla de resultados\n"
    mensaje += "- El historial de la jornada actual\n"
    mensaje += "- La memoria del sistema\n\n"
    mensaje += "Los archivos Excel/PDF guardados se MANTENDRAN.\n"
    mensaje += "El contador de sesiones se reiniciara a 1."
    
    if resultados:
        mensaje += f"\n\nADVERTENCIA: Hay {len(resultados)} resultado(s) sin guardar."
    
    respuesta = messagebox.askyesno("Nueva Jornada", mensaje)
    
    if respuesta:
        # Si hay resultados sin guardar, preguntar si desea guardarlos
        if resultados:
            guardar = messagebox.askyesno(
                "Guardar Resultados",
                "¿Desea guardar los resultados antes de limpiar?"
            )
            if guardar:
                exportar_resultados()
        
        # Limpiar memoria
        historial_sesiones_jornada.clear()
        corredores.clear()
        resultados.clear()
        lista_corredores.delete(0, END)
        
        # Reiniciar variables
        sesion_en_curso = False
        numero_sesion = 1
        distancia = 0
        cantidad_corredores = 0
        
        # Reiniciar interfaz
        frame_corredores.pack_forget()
        btn_iniciar.pack_forget()
        btn_cerrar_sesion.pack_forget()
        
        resetear_cronometro()
        resetear_animacion()
        semaforo_apagar()
        
        # Limpiar campos de entrada
        entry_distancia.delete(0, END)
        entry_cantidad.delete(0, END)
        
        lbl_corredor["text"] = "Esperando configuracion..."
        lbl_cuenta["text"] = ""
        
        # Actualizar tabla (vacia)
        actualizar_tabla()
        
        # Reiniciar archivo de historial local (numero de sesion)
        if os.path.exists(ARCHIVO_HISTORIAL):
            os.remove(ARCHIVO_HISTORIAL)
        
        estado["text"] = "Nueva jornada iniciada. Configure la primera sesion."
        estado["fg"] = "lime"
        
        btn_iniciar["state"] = NORMAL
        btn_iniciar["bg"] = "#ff7a00"

# ---------------------------
# CERRAR SISTEMA COMPLETAMENTE
# ---------------------------

def cerrar_sistema():
    """Cierra la aplicacion completamente."""
    mensaje = "¿Esta seguro que desea CERRAR el sistema?\n\n"
    mensaje += "La aplicacion se cerrara completamente."
    
    if resultados:
        mensaje += f"\n\nADVERTENCIA: Hay {len(resultados)} resultado(s) sin guardar."
    
    respuesta = messagebox.askyesno("Cerrar Sistema", mensaje)
    
    if respuesta:
        # Si hay resultados sin guardar, preguntar si desea guardarlos
        if resultados:
            guardar = messagebox.askyesno(
                "Guardar Resultados",
                "¿Desea guardar los resultados antes de cerrar?"
            )
            if guardar:
                exportar_resultados()
        
        # Cerrar conexion Arduino
        if arduino:
            try:
                arduino.close()
            except:
                pass
        
        # Cerrar ventana
        root.destroy()

# ---------------------------
# INICIAR SESION
# ---------------------------

def iniciar_sesion():
    global sesion_en_curso
    
    if sesion_en_curso:
        estado["text"] = "Ya hay una sesion en curso"
        estado["fg"] = "orange"
        return
    
    if distancia == 0:
        estado["text"] = "Configure la sesion primero"
        estado["fg"] = "orange"
        return

    if len(corredores) != cantidad_corredores:
        estado["text"] = f"Faltan corredores. Ingresados: {len(corredores)}/{cantidad_corredores}"
        estado["fg"] = "orange"
        return

    sesion_en_curso = True
    btn_iniciar["state"] = DISABLED
    btn_iniciar["bg"] = "#666"
    btn_cerrar_sesion["state"] = DISABLED
    
    thread = threading.Thread(target=correr_pruebas)
    thread.daemon = True
    thread.start()

# ---------------------------
# CORRER PRUEBAS
# ---------------------------

def correr_pruebas():
    global sesion_en_curso, numero_sesion
    
    for idx, nombre in enumerate(corredores):
        
        # Verificar si la sesion fue cancelada
        if not sesion_en_curso:
            break
        
        resetear_cronometro()
        resetear_animacion()
        
        lbl_corredor["text"] = f"Turno: {nombre}"
        lbl_corredor["fg"] = "white"
        estado["text"] = f"Turno de {nombre} - Preparandose..."
        root.update()

        time.sleep(1)

        # Secuencia de semaforo y cuenta regresiva
        cuenta_regresiva()

        # Armar el sistema
        enviar_comando("ARMAR")

        lbl_corredor["text"] = f"{nombre} - CORRIENDO!"
        lbl_corredor["fg"] = "cyan"
        estado["text"] = f"Esperando que {nombre} cruce la salida..."
        root.update()

        # Esperar deteccion de inicio
        inicio_detectado = False
        timeout_inicio = time.time() + 30
        
        while not inicio_detectado and time.time() < timeout_inicio:
            if not sesion_en_curso:
                break
                
            linea = leer_arduino()
            
            if linea == "INICIO":
                inicio_detectado = True
                iniciar_cronometro()
                estado["text"] = f"{nombre} ha comenzado a correr!"
                root.update()
            
            if arduino is None:
                time.sleep(1)
                inicio_detectado = True
                iniciar_cronometro()
                break
            
            time.sleep(0.01)
            root.update()

        if not inicio_detectado:
            if sesion_en_curso:
                estado["text"] = f"Timeout esperando a {nombre}"
                estado["fg"] = "red"
            continue

        # Esperar llegada
        llegada_detectada = False
        timeout_llegada = time.time() + 300
        
        while not llegada_detectada and time.time() < timeout_llegada:
            if not sesion_en_curso:
                break
                
            linea = leer_arduino()

            if linea and "TIEMPO" in linea:
                tiempo = float(linea.split(":")[1])
                
                detener_cronometro()
                
                # Sincronizar el cronometro visual con el tiempo real del Arduino
                global tiempo_cronometro
                tiempo_cronometro = tiempo
                minutos = int(tiempo // 60)
                segundos = int(tiempo % 60)
                centesimas = int((tiempo * 100) % 100)
                lbl_cronometro["text"] = f"{minutos:02d}:{segundos:02d}.{centesimas:02d}"
                root.update()
                
                animacion_llegada()
                semaforo_apagar()
                
                velocidad = distancia / tiempo

                resultados.append({
                    "Corredor": nombre,
                    "Tiempo (s)": tiempo,
                    "Velocidad (m/s)": velocidad,
                    "Velocidad (km/h)": velocidad * 3.6
                })

                actualizar_tabla()

                lbl_corredor["text"] = f"{nombre} - TERMINO!"
                lbl_corredor["fg"] = "lime"
                estado["text"] = f"{nombre} termino en {tiempo:.3f} segundos ({minutos:02d}:{segundos:02d}.{centesimas:02d})"
                estado["fg"] = "lime"

                llegada_detectada = True
            
            if arduino is None:
                time.sleep(3)
                tiempo = tiempo_cronometro if tiempo_cronometro > 0 else 5.0
                
                detener_cronometro()
                animacion_llegada()
                
                velocidad = distancia / tiempo if tiempo > 0 else 0

                resultados.append({
                    "Corredor": nombre,
                    "Tiempo (s)": tiempo,
                    "Velocidad (m/s)": velocidad,
                    "Velocidad (km/h)": velocidad * 3.6
                })

                actualizar_tabla()
                lbl_corredor["text"] = f"{nombre} - TERMINO!"
                estado["text"] = f"{nombre} (simulacion): {tiempo:.3f} s"
                llegada_detectada = True

            time.sleep(0.01)
            root.update()

        time.sleep(2)

    # Fin de la sesion
    if sesion_en_curso:
        time.sleep(1)
        root.update()
        
        estado["text"] = "SESION COMPLETADA! Exportando resultados..."
        estado["fg"] = "gold"
        lbl_corredor["text"] = "Sesion finalizada"
        root.update()
        
        # Actualizar tabla final con todos los resultados
        actualizar_tabla()
        root.update()
        
        # Exportar resultados
        print(f"[DEBUG] Exportando {len(resultados)} resultados:")
        for r in resultados:
            print(f"  - {r['Corredor']}: {r['Tiempo (s)']:.3f}s")
        
        exportar_resultados()
        
        # Incrementar numero de sesion para la proxima
        numero_sesion += 1
        
        estado["text"] = f"Sesion completada! Resultados guardados ({len(resultados)} corredores)"
        estado["fg"] = "lime"
        estado_arduino["text"] = f"{'[OK] Arduino conectado' if arduino_conectado else '[!] Modo simulacion (sin Arduino)'} | Sesion #{numero_sesion}"
    
    sesion_en_curso = False
    btn_iniciar["state"] = NORMAL
    btn_iniciar["bg"] = "#ff7a00"
    btn_cerrar_sesion["state"] = NORMAL

# ===========================================================
# INTERFAZ GRAFICA
# ===========================================================

root = Tk()
root.title("Sistema de Cronometraje Deportivo")
root.geometry("1500x850")
root.configure(bg="#0f172a")
root.resizable(True, True)
root.minsize(1300, 700)

# Manejar cierre de ventana
root.protocol("WM_DELETE_WINDOW", cerrar_sistema)

# Cargar numero de sesion
cargar_numero_sesion()

# ---------------------------
# TITULO
# ---------------------------

frame_titulo = Frame(root, bg="#0f172a")
frame_titulo.pack(fill=X, pady=5)

titulo = Label(
    frame_titulo,
    text="SISTEMA DE CRONOMETRAJE DEPORTIVO",
    font=("Arial", 28, "bold"),
    bg="#0f172a",
    fg="#00e5ff"
)
titulo.pack()

estado_arduino = Label(
    frame_titulo,
    text=f"{'[OK] Arduino conectado' if arduino_conectado else '[!] Modo simulacion (sin Arduino)'} | Sesion #{numero_sesion}",
    font=("Arial", 11),
    bg="#0f172a",
    fg="lime" if arduino_conectado else "orange"
)
estado_arduino.pack()

# ---------------------------
# CONTENEDOR PRINCIPAL
# ---------------------------

contenedor = Frame(root, bg="#0f172a")
contenedor.pack(expand=True, fill=BOTH, padx=10)

# ---------------------------
# PANEL IZQUIERDO
# ---------------------------

panel_izq = Frame(contenedor, bg="#111827", width=280)
panel_izq.pack(side=LEFT, fill=Y, padx=(0, 10))
panel_izq.pack_propagate(False)

scroll_frame = Frame(panel_izq, bg="#111827")
scroll_frame.pack(fill=BOTH, expand=True)

# Semaforo
Label(scroll_frame, text="SEMAFORO", font=("Arial", 12, "bold"), bg="#111827", fg="white").pack(pady=(5, 3))

canvas_semaforo = Canvas(scroll_frame, width=100, height=150, bg="#1a1a2e", highlightthickness=2, highlightbackground="#333")
canvas_semaforo.pack(pady=3)

canvas_semaforo.create_rectangle(15, 5, 85, 145, fill="#222", outline="#444", width=2)

rojo = canvas_semaforo.create_oval(25, 10, 75, 45, fill="grey", outline="#333", width=2)
amarillo = canvas_semaforo.create_oval(25, 55, 75, 90, fill="grey", outline="#333", width=2)
verde = canvas_semaforo.create_oval(25, 100, 75, 135, fill="grey", outline="#333", width=2)

# Separador
Frame(scroll_frame, height=2, bg="#333").pack(fill=X, pady=3, padx=10)

# Configuracion
Label(scroll_frame, text="CONFIGURACION", font=("Arial", 10, "bold"), bg="#111827", fg="#facc15").pack(pady=(3, 3))

Label(scroll_frame, text="Distancia (metros):", bg="#111827", fg="white", font=("Arial", 9)).pack()
entry_distancia = Entry(scroll_frame, font=("Arial", 11), width=10, justify=CENTER)
entry_distancia.pack(pady=2)
entry_distancia.insert(0, "100")

Label(scroll_frame, text="Cantidad de corredores:", bg="#111827", fg="white", font=("Arial", 9)).pack(pady=(3, 0))
entry_cantidad = Entry(scroll_frame, font=("Arial", 11), width=10, justify=CENTER)
entry_cantidad.pack(pady=2)
entry_cantidad.insert(0, "3")

Button(
    scroll_frame,
    text="Configurar sesion",
    command=configurar_sesion,
    bg="#3b82f6",
    fg="white",
    font=("Arial", 9, "bold"),
    cursor="hand2",
    width=14
).pack(pady=5)

# Frame de corredores (inicialmente oculto)
frame_corredores = Frame(scroll_frame, bg="#111827")

Frame(frame_corredores, height=2, bg="#333").pack(fill=X, pady=(0, 5), padx=10)

Label(frame_corredores, text="CORREDORES", font=("Arial", 10, "bold"), bg="#111827", fg="#22c55e").pack()

Label(frame_corredores, text="Nombre:", bg="#111827", fg="white", font=("Arial", 9)).pack(pady=(3, 0))
entry_nombre = Entry(frame_corredores, font=("Arial", 11), width=18, justify=CENTER)
entry_nombre.pack(pady=2, padx=5)

Button(
    frame_corredores,
    text="Agregar",
    command=agregar_corredor,
    bg="#22c55e",
    fg="white",
    font=("Arial", 9, "bold"),
    cursor="hand2",
    width=12
).pack(pady=3)

Label(frame_corredores, text="Registrados:", bg="#111827", fg="white", font=("Arial", 8)).pack(pady=(3, 0))

# Frame contenedor para lista con scrollbar
frame_lista_corredores = Frame(frame_corredores, bg="#111827")
frame_lista_corredores.pack(pady=3, padx=5)

# Scrollbar vertical
scroll_corredores = Scrollbar(frame_lista_corredores, orient=VERTICAL)
scroll_corredores.pack(side=RIGHT, fill=Y)

# Lista de corredores con scrollbar
lista_corredores = Listbox(
    frame_lista_corredores, 
    height=4, 
    font=("Consolas", 9), 
    bg="#1e293b", 
    fg="white", 
    selectbackground="#3b82f6", 
    width=18,
    yscrollcommand=scroll_corredores.set
)
lista_corredores.pack(side=LEFT, fill=BOTH)

# Vincular scrollbar con lista
scroll_corredores.config(command=lista_corredores.yview)

# ---------------------------
# PANEL CENTRO
# ---------------------------

panel_centro = Frame(contenedor, bg="#0f172a")
panel_centro.pack(side=LEFT, expand=True, fill=BOTH)

# Cronometro grande
frame_cronometro = Frame(panel_centro, bg="#111827", pady=10, padx=30)
frame_cronometro.pack(pady=5)

Label(frame_cronometro, text="CRONOMETRO", font=("Arial", 14, "bold"), bg="#111827", fg="#facc15").pack()

lbl_cronometro = Label(
    frame_cronometro,
    text="00:00.00",
    font=("Consolas", 64, "bold"),
    bg="#111827",
    fg="white"
)
lbl_cronometro.pack(pady=5)

# Cuenta regresiva / mensajes
lbl_cuenta = Label(
    panel_centro,
    text="",
    font=("Arial", 48, "bold"),
    bg="#0f172a",
    fg="white"
)
lbl_cuenta.pack(pady=5)

# Nombre del corredor actual
lbl_corredor = Label(
    panel_centro,
    text="Esperando configuracion...",
    font=("Arial", 22, "bold"),
    bg="#0f172a",
    fg="white"
)
lbl_corredor.pack(pady=5)

# ---------------------------
# PISTA ANIMADA
# ---------------------------

frame_pista = Frame(panel_centro, bg="#0f172a")
frame_pista.pack(pady=5)

Label(frame_pista, text="PISTA DE CARRERA", font=("Arial", 11, "bold"), bg="#0f172a", fg="white").pack()

canvas_pista = Canvas(frame_pista, width=450, height=70, bg="#1a472a", highlightthickness=2, highlightbackground="#333")
canvas_pista.pack(pady=3)

# Linea de carrera
canvas_pista.create_line(0, 35, 450, 35, fill="#fff", width=2, dash=(10, 5))

# Salida
canvas_pista.create_rectangle(25, 8, 40, 62, fill="#00aa00", outline="white")
txt_salida = canvas_pista.create_text(33, 35, text="S", font=("Arial", 10, "bold"), fill="white")

# Meta
canvas_pista.create_rectangle(410, 8, 425, 62, fill="#aa0000", outline="white")
txt_meta = canvas_pista.create_text(417, 35, text="M", font=("Arial", 10, "bold"), fill="white")

# Sprite de corredor (figura de persona corriendo - usando simbolo de runner)
corredor_sprite = canvas_pista.create_text(40, 35, text="\u26F9", font=("Arial", 24, "bold"), fill="yellow")

# Boton INICIAR - Se mostrara debajo de la pista cuando todos los corredores esten registrados
btn_iniciar = Button(
    panel_centro,
    text="INICIAR CARRERA",
    command=iniciar_sesion,
    font=("Arial", 18, "bold"),
    bg="#ff7a00",
    fg="white",
    width=20,
    height=2,
    cursor="hand2",
    activebackground="#ff9500",
    relief="raised",
    bd=4
)
# El boton se muestra con btn_iniciar.pack() cuando todos los corredores estan registrados

# Boton CERRAR SESION - Para finalizar la sesion anticipadamente
btn_cerrar_sesion = Button(
    panel_centro,
    text="CERRAR SESION",
    command=cerrar_sesion_anticipada,
    font=("Arial", 12, "bold"),
    bg="#dc2626",
    fg="white",
    width=20,
    cursor="hand2",
    activebackground="#b91c1c"
)

# ---------------------------
# PANEL DERECHO (RESULTADOS) - MAS ANCHO
# ---------------------------

panel_der = Frame(contenedor, bg="#111827", width=520)
panel_der.pack(side=RIGHT, fill=Y, padx=(10, 0))
panel_der.pack_propagate(False)

Label(
    panel_der,
    text="TABLA DE RESULTADOS",
    font=("Arial", 18, "bold"),
    bg="#111827",
    fg="#facc15"
).pack(pady=10)

# Frame para la tabla con scrollbar
frame_tabla = Frame(panel_der, bg="#111827")
frame_tabla.pack(pady=5, padx=10, fill=BOTH, expand=True)

# Scrollbar vertical
scrollbar_y = Scrollbar(frame_tabla)
scrollbar_y.pack(side=RIGHT, fill=Y)

tabla_posiciones = Text(
    frame_tabla,
    font=("Consolas", 11, "bold"),
    bg="#1e293b",
    fg="white",
    width=52,
    height=25,
    padx=10,
    pady=10,
    yscrollcommand=scrollbar_y.set
)
tabla_posiciones.pack(side=LEFT, fill=BOTH, expand=True)

scrollbar_y.config(command=tabla_posiciones.yview)

# Tags para formato de tabla
tabla_posiciones.tag_configure("header", font=("Consolas", 11, "bold"), foreground="#00e5ff")
tabla_posiciones.tag_configure("header_mini", font=("Consolas", 10, "bold"), foreground="#00e5ff")
tabla_posiciones.tag_configure("separador", foreground="#555")
tabla_posiciones.tag_configure("separador_doble", foreground="#00e5ff")
tabla_posiciones.tag_configure("titulo_sesion", font=("Consolas", 12, "bold"), foreground="#facc15")
tabla_posiciones.tag_configure("titulo_historial", font=("Consolas", 12, "bold"), foreground="#a78bfa")
tabla_posiciones.tag_configure("subtitulo_sesion", font=("Consolas", 10, "bold"), foreground="#94a3b8")
tabla_posiciones.tag_configure("espera", foreground="#666", font=("Consolas", 11, "italic"))
tabla_posiciones.tag_configure("espacio", foreground="#1e293b")

# Tags para medallas - sesion actual
tabla_posiciones.tag_configure("oro", foreground="#FFD700", font=("Consolas", 12, "bold"))
tabla_posiciones.tag_configure("plata", foreground="#C0C0C0", font=("Consolas", 12, "bold"))
tabla_posiciones.tag_configure("bronce", foreground="#CD7F32", font=("Consolas", 12, "bold"))

# Tags para medallas - historial
tabla_posiciones.tag_configure("oro_hist", foreground="#FFD700", font=("Consolas", 10))
tabla_posiciones.tag_configure("plata_hist", foreground="#C0C0C0", font=("Consolas", 10))
tabla_posiciones.tag_configure("bronce_hist", foreground="#CD7F32", font=("Consolas", 10))
tabla_posiciones.tag_configure("hist_normal", foreground="#94a3b8", font=("Consolas", 10))

# Inicializar tabla
actualizar_tabla()

# ---------------------------
# ESTADO INFERIOR
# ---------------------------

frame_inferior = Frame(root, bg="#0f172a")
frame_inferior.pack(fill=X, pady=5)

estado = Label(
    frame_inferior,
    text="Configure la distancia y cantidad de corredores para comenzar",
    font=("Arial", 13, "bold"),
    bg="#0f172a",
    fg="white"
)
estado.pack(pady=3)

# Frame para botones inferiores
frame_botones_inf = Frame(frame_inferior, bg="#0f172a")
frame_botones_inf.pack(pady=5)

# Boton para iniciar nueva jornada (limpia memoria pero mantiene archivos)
btn_nueva_jornada = Button(
    frame_botones_inf,
    text="NUEVA JORNADA",
    command=nueva_jornada,
    font=("Arial", 10, "bold"),
    bg="#1e40af",
    fg="white",
    cursor="hand2",
    activebackground="#1d4ed8",
    width=15
)
btn_nueva_jornada.pack(side=LEFT, padx=5)

# Boton para cerrar el sistema completamente
btn_cerrar_sistema = Button(
    frame_botones_inf,
    text="SALIR",
    command=cerrar_sistema,
    font=("Arial", 10, "bold"),
    bg="#7f1d1d",
    fg="white",
    cursor="hand2",
    activebackground="#991b1b",
    width=10
)
btn_cerrar_sistema.pack(side=LEFT, padx=5)

# ---------------------------
# INICIAR APLICACION
# ---------------------------

if __name__ == "__main__":
    root.mainloop()
