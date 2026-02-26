"""
Utilidades para validar y procesar archivos subidos por los usuarios.
"""

import os
import sys
import pandas as pd  # pyright: ignore[reportMissingImports]
import random
from datetime import datetime, timedelta
from collections import defaultdict
from ortools.sat.python import cp_model  # pyright: ignore[reportMissingImports]
from .rotacion_utils import normalizar_jornada
from .models import Empleado, AsignacionTurnoHistorica


class Logger:
    """
    Clase para capturar prints y organizarlos por categoría.
    """
    def __init__(self, capturar_logs=True):
        self.capturar_logs = capturar_logs
        self.logs = {
            'scoring': [],  # Logs de cálculo de scoring
            'dias_regulares': [],  # Logs de asignación de días regulares
            'dias_especiales': [],  # Logs de asignación de días especiales
            'general': []  # Logs generales
        }
        self.stdout_original = sys.stdout
        self.stderr_original = sys.stderr
        
    def log(self, mensaje, categoria='general'):
        """
        Agrega un mensaje a los logs.
        
        Args:
            mensaje: Mensaje a agregar
            categoria: Categoría del log ('scoring', 'dias_regulares', 'dias_especiales', 'general')
        """
        if self.capturar_logs:
            if categoria not in self.logs:
                categoria = 'general'
            self.logs[categoria].append(mensaje)
        # También imprimir en consola
        print(mensaje)
    
    def get_logs(self):
        """
        Retorna todos los logs organizados por categoría.
        
        Returns:
            dict: Diccionario con los logs por categoría
        """
        return self.logs
    
    def clear_logs(self):
        """Limpia todos los logs."""
        for categoria in self.logs:
            self.logs[categoria] = []


# Variable global para el logger
_logger_global = None

def set_logger(logger):
    """Establece el logger global."""
    global _logger_global
    _logger_global = logger

def get_logger():
    """Obtiene el logger global."""
    return _logger_global

def log_print(mensaje, categoria='general'):
    """
    Función helper para imprimir y capturar logs.
    
    Args:
        mensaje: Mensaje a imprimir/capturar
        categoria: Categoría del log ('scoring', 'dias_regulares', 'dias_especiales', 'general')
    """
    logger = get_logger()
    if logger:
        logger.log(mensaje, categoria)
    else:
        print(mensaje)


def validar_archivo_excel(archivo, tipo_archivo):
    """
    Valida que el archivo Excel tenga las columnas correctas.
    
    Args:
        archivo: Archivo subido (UploadedFile de Django)
        tipo_archivo: 'vacaciones', 'incapacidades' o 'licencias'
    
    Returns:
        tuple: (bool, str) - (es_valido, mensaje)
    """
    try:
        # Guardar la posición actual del archivo
        archivo.seek(0)
        
        # Leer el archivo Excel
        df = pd.read_excel(archivo)
        
        # Resetear la posición del archivo para que pueda ser leído de nuevo
        archivo.seek(0)
        
        # Columnas requeridas
        columnas_requeridas = ['ID', 'NOMBRE', 'FECHA INICIO', 'FECHA FINAL']
        
        # Verificar que existan las columnas
        columnas_faltantes = []
        for col in columnas_requeridas:
            if col not in df.columns:
                columnas_faltantes.append(col)
        
        if columnas_faltantes:
            mensaje = f"Columnas faltantes: {', '.join(columnas_faltantes)}"
            return False, mensaje
        
        # Verificar que tenga al menos una fila de datos
        if len(df) == 0:
            return False, "El archivo no contiene datos"
        
        # Todo está bien
        return True, f"Archivo válido. Se encontraron {len(df)} registros."
        
    except Exception as e:
        # Resetear la posición del archivo en caso de error
        try:
            archivo.seek(0)
        except Exception:
            pass
        return False, f"Error al leer el archivo: {str(e)}"


def guardar_archivo_subido(archivo, tipo_archivo):
    """
    Guarda el archivo subido en la carpeta data.
    
    Args:
        archivo: Archivo subido (UploadedFile de Django)
        tipo_archivo: 'vacaciones' o 'incapacidades'
    
    Returns:
        str: Ruta donde se guardó el archivo
    """
    # Obtener la ruta de la carpeta data
    base_dir = os.path.dirname(os.path.abspath(__file__))
    data_dir = os.path.join(base_dir, 'data')
    
    # Crear carpeta si no existe
    os.makedirs(data_dir, exist_ok=True)
    
    # Nombre del archivo según el tipo
    nombre_archivo = f"{tipo_archivo}.xlsx"
    ruta_destino = os.path.join(data_dir, nombre_archivo)
    
    # Guardar el archivo
    with open(ruta_destino, 'wb+') as destino:
        for chunk in archivo.chunks():
            destino.write(chunk)
    
    return ruta_destino


def obtener_info_archivo(tipo_archivo):
    """
    Obtiene información sobre un archivo guardado.
    
    Args:
        tipo_archivo: 'vacaciones' o 'incapacidades'
    
    Returns:
        dict: Información del archivo o None si no existe
    """
    base_dir = os.path.dirname(os.path.abspath(__file__))
    data_dir = os.path.join(base_dir, 'data')
    nombre_archivo = f"{tipo_archivo}.xlsx"
    ruta_archivo = os.path.join(data_dir, nombre_archivo)
    
    if not os.path.exists(ruta_archivo):
        return None
    
    # Obtener información del archivo
    tamano = os.path.getsize(ruta_archivo)
    fecha_modificacion = datetime.fromtimestamp(os.path.getmtime(ruta_archivo))
    
    # Leer cantidad de registros
    try:
        df = pd.read_excel(ruta_archivo)
        cantidad_registros = len(df)
    except Exception:
        cantidad_registros = 0
    
    return {
        'existe': True,
        'nombre': nombre_archivo,
        'ruta': ruta_archivo,
        'tamano': tamano,
        'fecha_modificacion': fecha_modificacion,
        'cantidad_registros': cantidad_registros
    }


def procesar_archivos_y_calcular_periodos(archivo_vacaciones, archivo_incapacidades, archivo_licencias, fecha_inicio, fecha_fin):
    """
    Procesa los archivos de vacaciones, incapacidades y licencias y calcula los períodos únicos
    donde cambia la cantidad de empleados disponibles.
    
    Args:
        archivo_vacaciones: Archivo subido de vacaciones (UploadedFile o None)
        archivo_incapacidades: Archivo subido de incapacidades (UploadedFile o None)
        archivo_licencias: Archivo subido de licencias (UploadedFile o None)
        fecha_inicio: Fecha de inicio del rango seleccionado (string 'YYYY-MM-DD')
        fecha_fin: Fecha de fin del rango seleccionado (string 'YYYY-MM-DD')
    
    Returns:
        list: Lista de diccionarios con períodos, cada uno con:
            - fecha_inicio: fecha de inicio del período
            - fecha_fin: fecha de fin del período
            - empleados_fuera: cantidad de empleados fuera en este período
            - ids_empleados_fuera: lista de IDs de empleados fuera
    """
    # Convertir fechas a datetime
    fecha_inicio_dt = pd.to_datetime(fecha_inicio)
    fecha_fin_dt = pd.to_datetime(fecha_fin)
    
    # Diccionario para contar empleados fuera por fecha
    # Clave: fecha, Valor: dict con {id_empleado: {'razon': 'vacaciones'|'incapacidades'|'licencias', 'nombre': nombre}}
    empleados_fuera_por_fecha = defaultdict(dict)
    
    # Procesar archivo de vacaciones
    if archivo_vacaciones:
        try:
            archivo_vacaciones.seek(0)
            df_vacaciones = pd.read_excel(archivo_vacaciones)
            archivo_vacaciones.seek(0)
            
            # Procesar cada registro
            for _, row in df_vacaciones.iterrows():
                try:
                    id_empleado = str(row['ID']).strip()
                    nombre_empleado = str(row.get('NOMBRE', id_empleado)).strip()
                    fecha_inicio_reg = pd.to_datetime(row['FECHA INICIO'])
                    fecha_fin_reg = pd.to_datetime(row['FECHA FINAL'])
                    
                    # Verificar si el rango se solapa con el rango seleccionado
                    if fecha_inicio_reg <= fecha_fin_dt and fecha_fin_reg >= fecha_inicio_dt:
                        # Calcular el rango de solapamiento
                        inicio_solapamiento = max(fecha_inicio_reg, fecha_inicio_dt)
                        fin_solapamiento = min(fecha_fin_reg, fecha_fin_dt)
                        
                        # Agregar el empleado a todas las fechas del rango de solapamiento
                        fecha_actual = inicio_solapamiento
                        while fecha_actual <= fin_solapamiento:
                            empleados_fuera_por_fecha[fecha_actual.date()][id_empleado] = {
                                'razon': 'vacaciones',
                                'nombre': nombre_empleado
                            }
                            fecha_actual += timedelta(days=1)
                except Exception as e:
                    print(f"Error procesando registro de vacaciones: {e}")
                    continue
        except Exception as e:
            print(f"Error procesando archivo de vacaciones: {e}")
    
    # Procesar archivo de incapacidades
    if archivo_incapacidades:
        try:
            archivo_incapacidades.seek(0)
            df_incapacidades = pd.read_excel(archivo_incapacidades)
            archivo_incapacidades.seek(0)
            
            # Procesar cada registro
            for _, row in df_incapacidades.iterrows():
                try:
                    id_empleado = str(row['ID']).strip()
                    nombre_empleado = str(row.get('NOMBRE', id_empleado)).strip()
                    fecha_inicio_reg = pd.to_datetime(row['FECHA INICIO'])
                    fecha_fin_reg = pd.to_datetime(row['FECHA FINAL'])
                    
                    # Verificar si el rango se solapa con el rango seleccionado
                    if fecha_inicio_reg <= fecha_fin_dt and fecha_fin_reg >= fecha_inicio_dt:
                        # Calcular el rango de solapamiento
                        inicio_solapamiento = max(fecha_inicio_reg, fecha_inicio_dt)
                        fin_solapamiento = min(fecha_fin_reg, fecha_fin_dt)
                        
                        # Agregar el empleado a todas las fechas del rango de solapamiento
                        fecha_actual = inicio_solapamiento
                        while fecha_actual <= fin_solapamiento:
                            # Si el empleado ya está en vacaciones, agregar incapacidad también
                            if id_empleado in empleados_fuera_por_fecha[fecha_actual.date()]:
                                empleados_fuera_por_fecha[fecha_actual.date()][id_empleado]['razon'] = 'vacaciones e incapacidades'
                            else:
                                empleados_fuera_por_fecha[fecha_actual.date()][id_empleado] = {
                                    'razon': 'incapacidades',
                                    'nombre': nombre_empleado
                                }
                            fecha_actual += timedelta(days=1)
                except Exception as e:
                    print(f"Error procesando registro de incapacidades: {e}")
                    continue
        except Exception as e:
            print(f"Error procesando archivo de incapacidades: {e}")
    
    # Procesar archivo de licencias
    if archivo_licencias:
        try:
            archivo_licencias.seek(0)
            df_licencias = pd.read_excel(archivo_licencias)
            archivo_licencias.seek(0)
            
            # Procesar cada registro
            for _, row in df_licencias.iterrows():
                try:
                    id_empleado = str(row['ID']).strip()
                    nombre_empleado = str(row.get('NOMBRE', id_empleado)).strip()
                    fecha_inicio_reg = pd.to_datetime(row['FECHA INICIO'])
                    fecha_fin_reg = pd.to_datetime(row['FECHA FINAL'])
                    
                    # Verificar si el rango se solapa con el rango seleccionado
                    if fecha_inicio_reg <= fecha_fin_dt and fecha_fin_reg >= fecha_inicio_dt:
                        # Calcular el rango de solapamiento
                        inicio_solapamiento = max(fecha_inicio_reg, fecha_inicio_dt)
                        fin_solapamiento = min(fecha_fin_reg, fecha_fin_dt)
                        
                        # Agregar el empleado a todas las fechas del rango de solapamiento
                        fecha_actual = inicio_solapamiento
                        while fecha_actual <= fin_solapamiento:
                            # Si el empleado ya está en vacaciones o incapacidades, agregar licencia también
                            if id_empleado in empleados_fuera_por_fecha[fecha_actual.date()]:
                                razon_actual = empleados_fuera_por_fecha[fecha_actual.date()][id_empleado].get('razon', '')
                                if 'licencias' not in razon_actual.lower() and 'licencia' not in razon_actual.lower():
                                    empleados_fuera_por_fecha[fecha_actual.date()][id_empleado]['razon'] = razon_actual + ' y licencias'
                            else:
                                empleados_fuera_por_fecha[fecha_actual.date()][id_empleado] = {
                                    'razon': 'licencias',
                                    'nombre': nombre_empleado
                                }
                            fecha_actual += timedelta(days=1)
                except Exception as e:
                    print(f"Error procesando registro de licencias: {e}")
                    continue
        except Exception as e:
            print(f"Error procesando archivo de licencias: {e}")
    
    # Si no hay empleados fuera, retornar un solo período
    if not empleados_fuera_por_fecha:
        return [{
            'fecha_inicio': fecha_inicio,
            'fecha_fin': fecha_fin,
            'empleados_fuera': 0,
            'ids_empleados_fuera': [],
            'info_empleados_fuera': []
        }]
    
    # Identificar períodos donde cambia la cantidad de empleados
    periodos = []
    fecha_actual = fecha_inicio_dt.date()
    
    while fecha_actual <= fecha_fin_dt.date():
        # Obtener empleados fuera en esta fecha
        empleados_fuera_actual = empleados_fuera_por_fecha.get(fecha_actual, {})
        cantidad_fuera_actual = len(empleados_fuera_actual)
        
        # Inicio de un nuevo período
        inicio_periodo = fecha_actual
        empleados_fuera_periodo = empleados_fuera_actual.copy()
        
        # Buscar hasta dónde se mantiene esta cantidad
        fecha_siguiente = fecha_actual + timedelta(days=1)
        
        while fecha_siguiente <= fecha_fin_dt.date():
            empleados_fuera_siguiente = empleados_fuera_por_fecha.get(fecha_siguiente, {})
            cantidad_fuera_siguiente = len(empleados_fuera_siguiente)
            
            # Si cambia la cantidad o los empleados, termina este período
            if cantidad_fuera_siguiente != cantidad_fuera_actual or set(empleados_fuera_siguiente.keys()) != set(empleados_fuera_periodo.keys()):
                break
            
            fecha_siguiente += timedelta(days=1)
        
        # Fin del período (un día antes de la fecha siguiente)
        fin_periodo = fecha_siguiente - timedelta(days=1)
        
        # Preparar información de empleados fuera para el período
        info_empleados = []
        for id_emp, info in sorted(empleados_fuera_periodo.items()):
            info_empleados.append({
                'id': id_emp,
                'nombre': info.get('nombre', id_emp),
                'razon': info.get('razon', 'desconocido')
            })
        
        # Agregar período
        periodos.append({
            'fecha_inicio': inicio_periodo.strftime('%Y-%m-%d'),
            'fecha_fin': fin_periodo.strftime('%Y-%m-%d'),
            'empleados_fuera': cantidad_fuera_actual,
            'ids_empleados_fuera': sorted(list(empleados_fuera_periodo.keys())),
            'info_empleados_fuera': info_empleados
        })
        
        # Continuar desde la fecha siguiente
        fecha_actual = fecha_siguiente
    
    return periodos


def calcular_periodos_por_cargo(archivo_vacaciones, archivo_incapacidades, archivo_licencias, fecha_inicio, fecha_fin, ids_empleados_cargo):
    """
    Calcula períodos específicos para un cargo dado, basándose solo en los empleados de ese cargo.
    
    Args:
        archivo_vacaciones: Archivo subido de vacaciones (UploadedFile o None)
        archivo_incapacidades: Archivo subido de incapacidades (UploadedFile o None)
        archivo_licencias: Archivo subido de licencias (UploadedFile o None)
        fecha_inicio: Fecha de inicio del rango seleccionado (string 'YYYY-MM-DD')
        fecha_fin: Fecha de fin del rango seleccionado (string 'YYYY-MM-DD')
        ids_empleados_cargo: set o list con los IDs de empleados del cargo específico
    
    Returns:
        list: Lista de diccionarios con períodos específicos del cargo, cada uno con:
            - fecha_inicio: fecha de inicio del período
            - fecha_fin: fecha de fin del período
            - empleados_fuera: cantidad de empleados fuera en este período
            - ids_empleados_fuera: lista de IDs de empleados fuera
            - info_empleados_fuera: lista con información de empleados fuera
    """
    # Convertir ids_empleados_cargo a set para búsquedas rápidas
    ids_empleados_cargo = set(str(id_emp).strip() for id_emp in ids_empleados_cargo)
    
    # Convertir fechas a datetime
    fecha_inicio_dt = pd.to_datetime(fecha_inicio)
    fecha_fin_dt = pd.to_datetime(fecha_fin)
    
    # Diccionario para contar empleados fuera por fecha (solo del cargo)
    empleados_fuera_por_fecha = defaultdict(dict)
    
    # Procesar archivo de vacaciones
    if archivo_vacaciones:
        try:
            archivo_vacaciones.seek(0)
            df_vacaciones = pd.read_excel(archivo_vacaciones)
            archivo_vacaciones.seek(0)
            
            # Procesar cada registro
            for _, row in df_vacaciones.iterrows():
                try:
                    id_empleado = str(row['ID']).strip()
                    # Solo procesar si el empleado pertenece a este cargo
                    if id_empleado not in ids_empleados_cargo:
                        continue
                    
                    nombre_empleado = str(row.get('NOMBRE', id_empleado)).strip()
                    fecha_inicio_reg = pd.to_datetime(row['FECHA INICIO'])
                    fecha_fin_reg = pd.to_datetime(row['FECHA FINAL'])
                    
                    # Verificar si el rango se solapa con el rango seleccionado
                    if fecha_inicio_reg <= fecha_fin_dt and fecha_fin_reg >= fecha_inicio_dt:
                        # Calcular el rango de solapamiento
                        inicio_solapamiento = max(fecha_inicio_reg, fecha_inicio_dt)
                        fin_solapamiento = min(fecha_fin_reg, fecha_fin_dt)
                        
                        # Agregar el empleado a todas las fechas del rango de solapamiento
                        fecha_actual = inicio_solapamiento
                        while fecha_actual <= fin_solapamiento:
                            empleados_fuera_por_fecha[fecha_actual.date()][id_empleado] = {
                                'razon': 'vacaciones',
                                'nombre': nombre_empleado
                            }
                            fecha_actual += timedelta(days=1)
                except Exception as e:
                    print(f"Error procesando registro de vacaciones: {e}")
                    continue
        except Exception as e:
            print(f"Error procesando archivo de vacaciones: {e}")
    
    # Procesar archivo de incapacidades
    if archivo_incapacidades:
        try:
            archivo_incapacidades.seek(0)
            df_incapacidades = pd.read_excel(archivo_incapacidades)
            archivo_incapacidades.seek(0)
            
            # Procesar cada registro
            for _, row in df_incapacidades.iterrows():
                try:
                    id_empleado = str(row['ID']).strip()
                    # Solo procesar si el empleado pertenece a este cargo
                    if id_empleado not in ids_empleados_cargo:
                        continue
                    
                    nombre_empleado = str(row.get('NOMBRE', id_empleado)).strip()
                    fecha_inicio_reg = pd.to_datetime(row['FECHA INICIO'])
                    fecha_fin_reg = pd.to_datetime(row['FECHA FINAL'])
                    
                    # Verificar si el rango se solapa con el rango seleccionado
                    if fecha_inicio_reg <= fecha_fin_dt and fecha_fin_reg >= fecha_inicio_dt:
                        # Calcular el rango de solapamiento
                        inicio_solapamiento = max(fecha_inicio_reg, fecha_inicio_dt)
                        fin_solapamiento = min(fecha_fin_reg, fecha_fin_dt)
                        
                        # Agregar el empleado a todas las fechas del rango de solapamiento
                        fecha_actual = inicio_solapamiento
                        while fecha_actual <= fin_solapamiento:
                            # Si el empleado ya está en vacaciones, agregar incapacidad también
                            if id_empleado in empleados_fuera_por_fecha[fecha_actual.date()]:
                                empleados_fuera_por_fecha[fecha_actual.date()][id_empleado]['razon'] = 'vacaciones e incapacidades'
                            else:
                                empleados_fuera_por_fecha[fecha_actual.date()][id_empleado] = {
                                    'razon': 'incapacidades',
                                    'nombre': nombre_empleado
                                }
                            fecha_actual += timedelta(days=1)
                except Exception as e:
                    print(f"Error procesando registro de incapacidades: {e}")
                    continue
        except Exception as e:
            print(f"Error procesando archivo de incapacidades: {e}")
    
    # Procesar archivo de licencias
    if archivo_licencias:
        try:
            archivo_licencias.seek(0)
            df_licencias = pd.read_excel(archivo_licencias)
            archivo_licencias.seek(0)
            
            # Procesar cada registro
            for _, row in df_licencias.iterrows():
                try:
                    id_empleado = str(row['ID']).strip()
                    # Solo procesar si el empleado pertenece a este cargo
                    if id_empleado not in ids_empleados_cargo:
                        continue
                    
                    nombre_empleado = str(row.get('NOMBRE', id_empleado)).strip()
                    fecha_inicio_reg = pd.to_datetime(row['FECHA INICIO'])
                    fecha_fin_reg = pd.to_datetime(row['FECHA FINAL'])
                    
                    # Verificar si el rango se solapa con el rango seleccionado
                    if fecha_inicio_reg <= fecha_fin_dt and fecha_fin_reg >= fecha_inicio_dt:
                        # Calcular el rango de solapamiento
                        inicio_solapamiento = max(fecha_inicio_reg, fecha_inicio_dt)
                        fin_solapamiento = min(fecha_fin_reg, fecha_fin_dt)
                        
                        # Agregar el empleado a todas las fechas del rango de solapamiento
                        fecha_actual = inicio_solapamiento
                        while fecha_actual <= fin_solapamiento:
                            # Si el empleado ya está en vacaciones o incapacidades, agregar licencia también
                            if id_empleado in empleados_fuera_por_fecha[fecha_actual.date()]:
                                razon_actual = empleados_fuera_por_fecha[fecha_actual.date()][id_empleado].get('razon', '')
                                if 'licencias' not in razon_actual.lower() and 'licencia' not in razon_actual.lower():
                                    empleados_fuera_por_fecha[fecha_actual.date()][id_empleado]['razon'] = razon_actual + ' y licencias'
                            else:
                                empleados_fuera_por_fecha[fecha_actual.date()][id_empleado] = {
                                    'razon': 'licencias',
                                    'nombre': nombre_empleado
                                }
                            fecha_actual += timedelta(days=1)
                except Exception as e:
                    print(f"Error procesando registro de licencias: {e}")
                    continue
        except Exception as e:
            print(f"Error procesando archivo de licencias: {e}")
    
    # Si no hay empleados fuera, retornar un solo período
    if not empleados_fuera_por_fecha:
        return [{
            'fecha_inicio': fecha_inicio,
            'fecha_fin': fecha_fin,
            'empleados_fuera': 0,
            'ids_empleados_fuera': [],
            'info_empleados_fuera': []
        }]
    
    # Identificar períodos donde cambia la cantidad de empleados
    periodos = []
    fecha_actual = fecha_inicio_dt.date()
    
    while fecha_actual <= fecha_fin_dt.date():
        # Obtener empleados fuera en esta fecha
        empleados_fuera_actual = empleados_fuera_por_fecha.get(fecha_actual, {})
        cantidad_fuera_actual = len(empleados_fuera_actual)
        
        # Inicio de un nuevo período
        inicio_periodo = fecha_actual
        empleados_fuera_periodo = empleados_fuera_actual.copy()
        
        # Buscar hasta dónde se mantiene esta cantidad
        fecha_siguiente = fecha_actual + timedelta(days=1)
        
        while fecha_siguiente <= fecha_fin_dt.date():
            empleados_fuera_siguiente = empleados_fuera_por_fecha.get(fecha_siguiente, {})
            cantidad_fuera_siguiente = len(empleados_fuera_siguiente)
            
            # Si cambia la cantidad o los empleados, termina este período
            if cantidad_fuera_siguiente != cantidad_fuera_actual or set(empleados_fuera_siguiente.keys()) != set(empleados_fuera_periodo.keys()):
                break
            
            fecha_siguiente += timedelta(days=1)
        
        # Fin del período (un día antes de la fecha siguiente)
        fin_periodo = fecha_siguiente - timedelta(days=1)
        
        # Preparar información de empleados fuera para el período
        info_empleados = []
        for id_emp, info in sorted(empleados_fuera_periodo.items()):
            info_empleados.append({
                'id': id_emp,
                'nombre': info.get('nombre', id_emp),
                'razon': info.get('razon', 'desconocido')
            })
        
        # Agregar período
        periodos.append({
            'fecha_inicio': inicio_periodo.strftime('%Y-%m-%d'),
            'fecha_fin': fin_periodo.strftime('%Y-%m-%d'),
            'empleados_fuera': cantidad_fuera_actual,
            'ids_empleados_fuera': sorted(list(empleados_fuera_periodo.keys())),
            'info_empleados_fuera': info_empleados
        })
        
        # Continuar desde la fecha siguiente
        fecha_actual = fecha_siguiente
    
    return periodos


def cargar_turnos_info(grupo: str) -> dict:
    """
    Carga el mapeo turno->jornada desde el archivo Excel según el grupo.
    
    Args:
        grupo: Nombre del grupo para cargar la hoja correspondiente
        
    Returns:
        dict: Diccionario con mapeo {turno: jornada}
    """
    turnos_info = {}
    try:
        excel_path = os.path.join(os.path.dirname(__file__), 'data', 'turnos.xlsx')
        if os.path.exists(excel_path):
            df_turnos = pd.read_excel(excel_path, sheet_name=grupo)
            for _, row in df_turnos.iterrows():
                turno = str(row.get('Turno', '')).strip()
                jornada = str(row.get('Jornada', '')).strip()
                if turno and jornada:
                    turnos_info[turno] = jornada
            
    except Exception as e:
        print(f"Advertencia: No se pudo cargar el mapeo de turnos para grupo '{grupo}': {e}")
    return turnos_info


def cargar_horarios_turnos(grupo: str) -> dict:
    """
    Carga los horarios de inicio y fin de cada turno desde el archivo Excel.
    
    Args:
        grupo: Nombre del grupo para cargar la hoja correspondiente
        
    Returns:
        dict: Diccionario con estructura {turno: {'inicio': time, 'fin': time, 'jornada': str}}
    """
    print("")
    print("="*80)
    print("=== (cargar_horarios_turnos) Inicio de la función cargar_horarios_turnos ===")
    print("="*80)
    print("")
    horarios_turnos = {}
    try:
        excel_path = os.path.join(os.path.dirname(__file__), 'data', 'turnos.xlsx')
        if os.path.exists(excel_path):
            df_turnos = pd.read_excel(excel_path, sheet_name=grupo)
            for _, row in df_turnos.iterrows():
                turno = str(row.get('Turno', '')).strip()
                if not turno:
                    continue
                
                # Obtener horarios (pueden venir como time, datetime, o string)
                inicio_raw = row.get('Inicio', '')
                fin_raw = row.get('Fin', '')
                jornada = str(row.get('Jornada', '')).strip()
                
                # Convertir a time si es necesario
                inicio_time = None
                fin_time = None
                
                if pd.notna(inicio_raw):
                    # Primero verificar si ya es un objeto time
                    from datetime import time as time_type
                    if isinstance(inicio_raw, time_type):
                        inicio_time = inicio_raw
                    elif isinstance(inicio_raw, pd.Timestamp):
                        inicio_time = inicio_raw.time()
                    elif hasattr(inicio_raw, 'time') and callable(inicio_raw.time):
                        inicio_time = inicio_raw.time()
                    elif isinstance(inicio_raw, str):
                        # Intentar parsear como hora
                        try:
                            inicio_time = pd.to_datetime(inicio_raw).time()
                        except Exception:
                            inicio_time = None
                
                if pd.notna(fin_raw):
                    from datetime import time as time_type
                    if isinstance(fin_raw, time_type):
                        fin_time = fin_raw
                    elif isinstance(fin_raw, pd.Timestamp):
                        fin_time = fin_raw.time()
                    elif hasattr(fin_raw, 'time') and callable(fin_raw.time):
                        fin_time = fin_raw.time()
                    elif isinstance(fin_raw, str):
                        try:
                            fin_time = pd.to_datetime(fin_raw).time()
                        except Exception:
                            fin_time = None
                
                if turno:
                    horarios_turnos[turno] = {
                        'inicio': inicio_time,
                        'fin': fin_time,
                        'jornada': jornada
                    }
            
            print(f"--- (cargar_horarios_turnos) Cargados {len(horarios_turnos)} turnos con horarios para grupo '{grupo}'")
            
    except Exception as e:
        print(f"Advertencia: No se pudo cargar los horarios de turnos para grupo '{grupo}': {e}")
    
    return horarios_turnos


def calcular_scoring_finesemana(
    list_empleados: list,
    cargo: str,
    fecha_limite: datetime,
    horarios_turnos: dict,
    dias_festivos: list = None
) -> dict:
    """
    Calcula el scoring de equidad para fines de semana basado en asignaciones históricas.
    
    Args:
        list_empleados: Lista de códigos de empleados
        cargo: Cargo/especialidad
        fecha_limite: Fecha límite para consultar histórico (opcional)
        horarios_turnos: Diccionario con horarios de turnos {turno: {'inicio': time, 'fin': time, 'jornada': str}}
        dias_festivos: Lista de fechas festivas en formato 'YYYY-MM-DD' (opcional)
    
    Returns:
        dict: {empleado_id: {'score': float, 'asignaciones_finesemana': int}}
    """
    log_print("\n=== (calcular_scoring_finesemana) Calculando scoring de fines de semana ===\n", 'scoring')
    
    # Convertir empleados a enteros
    list_empleados_int = [int(emp) for emp in list_empleados]
    
    # Pesos de scoring según el plan
    PESOS_SCORING = {
        'sabado_dia': 3,
        'sabado_noche': 5,
        'domingo_dia': 4,
        'festivo_dia': 4,
        'festivo_noche': 2
    }
    
    # Construir query para obtener asignaciones históricas de fines de semana
    query = AsignacionTurnoHistorica.objects.filter(
        cargo=cargo,
        empleado_id__in=list_empleados_int
    )
    
    if fecha_limite:
        query = query.filter(fecha__lt=fecha_limite.date())
    
    # Obtener asignaciones históricas
    asignaciones = query.values('empleado_id', 'fecha', 'turno').order_by('empleado_id', 'fecha')
    
    # Convertir a DataFrame
    if not asignaciones.exists():
        log_print("--- (calcular_scoring_finesemana) No se encontraron asignaciones históricas", 'scoring')
        return {emp: {'score': 0.0, 'asignaciones_finesemana': 0, 'score_total': 0.0, 'fines_semana_validos': 0} for emp in list_empleados_int}
    
    df_historico = pd.DataFrame(list(asignaciones))
    df_historico['fecha'] = pd.to_datetime(df_historico['fecha'])
    
    # Preparar datos: agregar información de día de semana y festivo
    df_historico['dia_semana'] = df_historico['fecha'].dt.dayofweek
    df_historico['fecha_str'] = df_historico['fecha'].dt.strftime('%Y-%m-%d')
    
    # Identificar festivos
    if dias_festivos:
        df_historico['es_festivo'] = df_historico['fecha_str'].isin(dias_festivos)
    else:
        df_historico['es_festivo'] = False
    
    # Identificar si es sábado (5) o domingo (6)
    df_historico['es_sabado'] = df_historico['dia_semana'] == 5
    df_historico['es_domingo'] = df_historico['dia_semana'] == 6
    df_historico['es_fin_semana_o_festivo'] = df_historico['es_sabado'] | df_historico['es_domingo'] | df_historico['es_festivo']
    
    # Obtener todas las asignaciones históricas (incluyendo VAC e INC) para contar días especiales válidos
    query_completo = AsignacionTurnoHistorica.objects.filter(
        cargo=cargo,
        empleado_id__in=list_empleados_int
    )
    if fecha_limite:
        query_completo = query_completo.filter(fecha__lt=fecha_limite.date())
    
    df_completo = pd.DataFrame(list(query_completo.values('empleado_id', 'fecha', 'turno')))
    if not df_completo.empty:
        df_completo['fecha'] = pd.to_datetime(df_completo['fecha'])
        df_completo['dia_semana'] = df_completo['fecha'].dt.dayofweek
        df_completo['es_sabado'] = df_completo['dia_semana'] == 5
        df_completo['es_domingo'] = df_completo['dia_semana'] == 6
        
        # Agregar columna para identificar festivos
        if dias_festivos:
            df_completo['fecha_str'] = df_completo['fecha'].dt.strftime('%Y-%m-%d')
            df_completo['es_festivo'] = df_completo['fecha_str'].isin(dias_festivos)
        else:
            df_completo['es_festivo'] = False
        
        df_completo['es_fin_semana_o_festivo'] = df_completo['es_sabado'] | df_completo['es_domingo'] | df_completo['es_festivo']
    
    # Mapear turnos a jornadas usando horarios_turnos
    def obtener_jornada_turno(turno: str) -> str:
        if pd.isna(turno) or turno == '':
            return ''
        turno_str = str(turno).strip()
        if turno_str in horarios_turnos:
            jornada_raw = horarios_turnos[turno_str].get('jornada', '')
            return normalizar_jornada(jornada_raw)
        return ''
    
    df_historico['jornada'] = df_historico['turno'].apply(obtener_jornada_turno)
    
    # Inicializar resultados
    resultados = {emp: {'score': 0.0, 'asignaciones_finesemana': 0, 'score_total': 0.0, 'fines_semana_validos': 0} for emp in list_empleados_int}
    
    # Ordenar por fecha ascendente para verificar consecutivos correctamente
    df_historico_ordenado = df_historico.sort_values(['empleado_id', 'fecha'], ascending=[True, True])
    
    # Calcular scoring para cada empleado individualmente
    log_print(f"--- (calcular_scoring_finesemana) Calculando fecha límite individual y scoring por empleado:", 'scoring')
    log_print(f"--- (calcular_scoring_finesemana) {'='*80}", 'scoring')
    
    for empleado in list_empleados_int:
        # Obtener todas las asignaciones de este empleado
        asignaciones_empleado = df_historico_ordenado[
            df_historico_ordenado['empleado_id'] == empleado
        ].sort_values('fecha')
        
        if len(asignaciones_empleado) == 0:
            resultados[empleado] = {
                'score': 0.0,
                'asignaciones_finesemana': 0,
                'score_total': 0.0,
                'fines_semana_validos': 0
            }
            log_print(f"--- (calcular_scoring_finesemana) Empleado {empleado}: Sin asignaciones históricas", 'scoring')
            continue
        
        # Encontrar fecha límite individual: día después de 5 DES consecutivos
        # Buscar desde la fecha más reciente hacia atrás
        turno_upper = asignaciones_empleado['turno'].astype(str).str.upper()
        es_des = turno_upper == 'DES'
        
        fecha_limite_empleado = None
        consecutivos_des = 0
        fecha_ultimo_des = None
        
        # Ordenar por fecha descendente (más reciente primero)
        asignaciones_empleado_desc = asignaciones_empleado.sort_values('fecha', ascending=False)
        
        # Iterar desde la fecha más reciente hacia la más antigua
        for idx, row in asignaciones_empleado_desc.iterrows():
            if es_des.loc[idx]:
                consecutivos_des += 1
                fecha_ultimo_des = row['fecha']
                
                # Si llegamos a 5 días consecutivos, calcular fecha límite (día después del 5to DES más reciente)
                if consecutivos_des == 5:
                    # fecha_ultimo_des es el 5to DES más reciente (el último de los 5 consecutivos)
                    fecha_limite_empleado = fecha_ultimo_des + timedelta(days=1)
                    log_print(f"--- (calcular_scoring_finesemana) Empleado {empleado}: 5 DES consecutivos encontrados (buscando desde fecha más reciente hacia atrás), fecha límite = {fecha_limite_empleado.date()}", 'scoring')
                    break
            else:
                # Si encontramos un día que no es DES, reiniciar el contador
                consecutivos_des = 0
                fecha_ultimo_des = None
        
        # Si no se encontraron 5 DES consecutivos, usar la fecha más antigua del empleado
        if fecha_limite_empleado is None:
            fecha_limite_empleado = asignaciones_empleado['fecha'].min()
            log_print(f"--- (calcular_scoring_finesemana) Empleado {empleado}: No se encontraron 5 DES consecutivos, usando fecha más antigua = {fecha_limite_empleado.date()}", 'scoring')
        
        # Filtrar asignaciones desde la fecha límite individual (excluir VAC e INC)
        turnos_excluidos_scoring = ['VAC', 'INC']
        df_emp_filtrado = asignaciones_empleado[
            (asignaciones_empleado['fecha'] >= fecha_limite_empleado) &
            asignaciones_empleado['turno'].notna() &
            (~turno_upper.isin(turnos_excluidos_scoring))
        ]
        
        # Contar días especiales válidos (sin VAC/INC) para este empleado desde su fecha límite hasta fecha_limite
        dias_especiales_validos = 0
        if not df_completo.empty:
            # Determinar fecha máxima hasta donde contar
            fecha_maxima = fecha_limite.date() if fecha_limite else df_completo['fecha'].max().date()
            
            df_emp_completo = df_completo[
                (df_completo['empleado_id'] == empleado) & 
                (df_completo['fecha'] >= pd.Timestamp(fecha_limite_empleado)) &
                (df_completo['fecha'] < pd.Timestamp(fecha_maxima)) &
                (df_completo['es_fin_semana_o_festivo'])
            ]
            
            # Contar días especiales donde NO hubo VAC o INC
            turno_upper_completo = df_emp_completo['turno'].astype(str).str.upper()
            df_emp_completo['es_vac_inc'] = turno_upper_completo.isin(['VAC', 'INC'])
            dias_especiales_validos = df_emp_completo[~df_emp_completo['es_vac_inc']]['fecha'].nunique()
        
        # Calcular score total para este empleado
        score_total = 0.0
        asignaciones_count = 0
        
        for _, row in df_emp_filtrado.iterrows():
            jornada = row['jornada']
            es_sabado = row['es_sabado']
            es_domingo = row['es_domingo']
            es_festivo = row.get('es_festivo', False)
            fecha = row['fecha']
            turno = row['turno']
            
            # Solo contar fines de semana (sábado, domingo, festivos)
            if es_sabado:
                if jornada in ['dia', 'manana', 'tarde']:
                    score_total += PESOS_SCORING['sabado_dia']
                    asignaciones_count += 1
                    log_print(f"--- (calcular_scoring_finesemana) Empleado {empleado}: Sábado día - {fecha.date()} - Turno: {turno}", 'scoring')
                elif jornada == 'noche':
                    score_total += PESOS_SCORING['sabado_noche']
                    asignaciones_count += 1
                    log_print(f"--- (calcular_scoring_finesemana) Empleado {empleado}: Sábado noche - {fecha.date()} - Turno: {turno}", 'scoring')
            elif es_domingo:
                # Solo contar domingos con jornada de día
                if jornada in ['dia', 'manana', 'tarde']:
                    score_total += PESOS_SCORING['domingo_dia']
                    asignaciones_count += 1
                    log_print(f"--- (calcular_scoring_finesemana) Empleado {empleado}: Domingo día - {fecha.date()} - Turno: {turno}", 'scoring')
            elif es_festivo:
                # Contar festivos según jornada
                if jornada in ['dia', 'manana', 'tarde']:
                    score_total += PESOS_SCORING['festivo_dia']
                    asignaciones_count += 1
                    log_print(f"--- (calcular_scoring_finesemana) Empleado {empleado}: Festivo día - {fecha.date()} - Turno: {turno}", 'scoring')
                elif jornada == 'noche':
                    score_total += PESOS_SCORING['festivo_noche']
                    asignaciones_count += 1
                    log_print(f"--- (calcular_scoring_finesemana) Empleado {empleado}: Festivo noche - {fecha.date()} - Turno: {turno}", 'scoring')
        
        # Calcular score promedio: dividir por días especiales válidos
        if dias_especiales_validos > 0:
            score_promedio = score_total / dias_especiales_validos
        else:
            # Si no hay días especiales válidos, usar el score total (evitar división por cero)
            score_promedio = score_total
        
        resultados[empleado] = {
            'score': score_promedio,
            'asignaciones_finesemana': asignaciones_count,
            'score_total': score_total,
            'fines_semana_validos': dias_especiales_validos
        }
        
        if dias_especiales_validos > 0:
            log_print(f"--- (calcular_scoring_finesemana) Empleado {empleado}: Suma={score_total:.2f} ÷ {dias_especiales_validos} días especiales válidos = Score promedio={score_promedio:.2f} (Asignaciones={asignaciones_count})", 'scoring')
        else:
            log_print(f"--- (calcular_scoring_finesemana) Empleado {empleado}: Suma={score_total:.2f} ÷ {dias_especiales_validos} días especiales válidos = Score promedio={score_promedio:.2f} (Asignaciones={asignaciones_count}) [Sin división: no hay días especiales válidos]", 'scoring')
    
    log_print(f"--- (calcular_scoring_finesemana) {'='*80}", 'scoring')
    
    return resultados


def aplicar_restriccion_24h(
    empleado: int,
    fecha: str,
    turno: str,
    horarios_turnos: dict,
    asignaciones_previas: dict,
    dias_festivos: list = None
) -> bool:
    """
    Verifica si un empleado puede trabajar en una fecha/turno según la restricción de 24 horas.
    
    Reglas:
    - Si empleado tiene turno Noche en Viernes → excluir de Sábado completo
    - Si empleado tiene turno Noche en Sábado/Festivo → excluir de Mañana y Tarde del día siguiente
    - Verificar que hayan pasado 24 horas desde el fin del turno anterior
    
    Args:
        empleado: ID del empleado
        fecha: Fecha en formato 'YYYY-MM-DD'
        turno: Código del turno a verificar
        horarios_turnos: Diccionario con horarios {turno: {'inicio': time, 'fin': time, 'jornada': str}}
        asignaciones_previas: Diccionario {empleado_id: {fecha_str: turno}} con asignaciones ya realizadas
        dias_festivos: Lista de fechas festivas en formato 'YYYY-MM-DD' (opcional)
    
    Returns:
        bool: True si puede trabajar, False si debe descansar (restricción de 24h)
    """
    fecha_dt = datetime.strptime(fecha, '%Y-%m-%d')
    dia_semana = fecha_dt.weekday()  # 0=Lunes, 4=Viernes, 5=Sábado, 6=Domingo
    
    # Obtener jornada del turno actual
    jornada_actual = ''
    if turno in horarios_turnos:
        jornada_actual = normalizar_jornada(horarios_turnos[turno].get('jornada', ''))
    
    # Verificar día anterior
    dia_anterior_dt = fecha_dt - timedelta(days=1)
    dia_anterior_str = dia_anterior_dt.strftime('%Y-%m-%d')
    dia_anterior_semana = dia_anterior_dt.weekday()
    
    # Obtener turno del día anterior del empleado
    turno_anterior = None
    if empleado in asignaciones_previas and dia_anterior_str in asignaciones_previas[empleado]:
        turno_anterior = asignaciones_previas[empleado][dia_anterior_str]
    
    if not turno_anterior or turno_anterior == 'DES':
        # No hay turno anterior o es descanso, puede trabajar
        return True
    
    # Obtener jornada del turno anterior
    jornada_anterior = ''
    if turno_anterior in horarios_turnos:
        jornada_anterior = normalizar_jornada(horarios_turnos[turno_anterior].get('jornada', ''))
    
    # Si el turno anterior no es Noche, no hay restricción
    if jornada_anterior != 'noche':
        return True
    
    # REGLA 1: Si turno anterior es Noche en Viernes → excluir de Sábado completo
    if dia_anterior_semana == 4 and dia_semana == 5:  # Viernes Noche → Sábado
        print(f"--- (aplicar_restriccion_24h) Empleado {empleado}: Bloqueado en {fecha} (Sábado) por turno Noche del Viernes anterior")
        return False
    
    # REGLA 2: Si turno anterior es Noche en Sábado/Festivo → excluir de Mañana y Tarde del día siguiente
    es_festivo_anterior = dias_festivos and dia_anterior_str in dias_festivos
    if (dia_anterior_semana == 5 or es_festivo_anterior) and dia_semana in [0, 5, 6]:
        # Si el turno actual es Mañana o Tarde, está bloqueado
        if jornada_actual in ['manana', 'tarde', 'dia']:
            print(f"--- (aplicar_restriccion_24h) Empleado {empleado}: Bloqueado en {fecha} (turno {turno}, {jornada_actual}) por turno Noche del día anterior")
            return False
    
    # REGLA 3: Verificar que hayan pasado 24 horas desde el fin del turno anterior
    if turno_anterior in horarios_turnos:
        fin_turno_anterior = horarios_turnos[turno_anterior].get('fin')
        if fin_turno_anterior:
            # Calcular datetime de fin del turno anterior
            fin_turno_anterior_dt = datetime.combine(dia_anterior_dt.date(), fin_turno_anterior)
            
            # Si el turno termina después de medianoche, ajustar al día siguiente
            if fin_turno_anterior < horarios_turnos[turno_anterior].get('inicio', fin_turno_anterior):
                fin_turno_anterior_dt += timedelta(days=1)
            
            # Calcular inicio del turno actual
            inicio_turno_actual = horarios_turnos.get(turno, {}).get('inicio')
            if inicio_turno_actual:
                inicio_turno_actual_dt = datetime.combine(fecha_dt.date(), inicio_turno_actual)
                
                # Calcular horas transcurridas
                horas_transcurridas = (inicio_turno_actual_dt - fin_turno_anterior_dt).total_seconds() / 3600
                
                if horas_transcurridas < 24:
                    print(f"--- (aplicar_restriccion_24h) Empleado {empleado}: Bloqueado en {fecha} (solo {horas_transcurridas:.1f}h desde fin del turno anterior)")
                    return False
    
    return True


def aplicar_restriccion_12h_dias_especiales(
    empleado: int,
    fecha: str,
    turno: str,
    horarios_turnos: dict,
    asignaciones_previas: dict,
    asignaciones_futuras_regulares: dict = None,
    dias_festivos: list = None
) -> bool:
    """
    Verifica si un empleado puede trabajar en un día especial según la restricción de 12 horas.
    
    Reglas para días especiales:
    - El turno del día anterior debe haber finalizado al menos 12 horas antes del inicio del turno a asignar
    - El turno del día siguiente (si es regular) debe iniciar al menos 12 horas después del fin del turno a asignar
    
    Args:
        empleado: ID del empleado
        fecha: Fecha en formato 'YYYY-MM-DD'
        turno: Código del turno a verificar
        horarios_turnos: Diccionario con horarios {turno: {'inicio': time, 'fin': time, 'jornada': str}}
        asignaciones_previas: Diccionario {empleado_id: {fecha_str: turno}} con asignaciones ya realizadas
        asignaciones_futuras_regulares: Diccionario {empleado_id: {fecha_str: turno}} con asignaciones futuras de días regulares
        dias_festivos: Lista de fechas festivas en formato 'YYYY-MM-DD' (opcional)
    
    Returns:
        bool: True si puede trabajar (cumple restricción de 12h), False si no
    """
    fecha_dt = datetime.strptime(fecha, '%Y-%m-%d')
    
    # Obtener horarios del turno actual
    if turno not in horarios_turnos:
        return True  # Si no hay horario, no se puede validar, permitir
    
    inicio_turno_actual = horarios_turnos[turno].get('inicio')
    fin_turno_actual = horarios_turnos[turno].get('fin')
    jornada_turno_actual = normalizar_jornada(horarios_turnos[turno].get('jornada', ''))
    
    # Si no hay horarios, usar horarios por defecto basados en la jornada
    if not inicio_turno_actual or not fin_turno_actual:
        from datetime import time as time_class
        
        if jornada_turno_actual == 'noche':
            # Turno nocturno típico: 20:00 - 06:00
            inicio_turno_actual = time_class(20, 0)
            fin_turno_actual = time_class(6, 0)
        elif jornada_turno_actual in ['manana', 'dia']:
            # Turno mañana/día típico: 06:00 - 14:00
            inicio_turno_actual = time_class(6, 0)
            fin_turno_actual = time_class(14, 0)
        elif jornada_turno_actual == 'tarde':
            # Turno tarde típico: 14:00 - 22:00
            inicio_turno_actual = time_class(14, 0)
            fin_turno_actual = time_class(22, 0)
        else:
            # Si no se puede determinar, no validar
            return True
    
    # Calcular datetime de inicio y fin del turno actual
    inicio_turno_actual_dt = datetime.combine(fecha_dt.date(), inicio_turno_actual)
    fin_turno_actual_dt = datetime.combine(fecha_dt.date(), fin_turno_actual)
    
    # Si el turno termina después de medianoche, ajustar al día siguiente
    if fin_turno_actual < inicio_turno_actual:
        fin_turno_actual_dt += timedelta(days=1)
    
    # VALIDACIÓN 1: Verificar turno del día anterior
    dia_anterior_dt = fecha_dt - timedelta(days=1)
    dia_anterior_str = dia_anterior_dt.strftime('%Y-%m-%d')
    
    if empleado in asignaciones_previas and dia_anterior_str in asignaciones_previas[empleado]:
        turno_anterior = asignaciones_previas[empleado][dia_anterior_str]
        
        if turno_anterior and turno_anterior != 'DES' and turno_anterior in horarios_turnos:
            fin_turno_anterior = horarios_turnos[turno_anterior].get('fin')
            
            if fin_turno_anterior:
                # Calcular datetime de fin del turno anterior
                fin_turno_anterior_dt = datetime.combine(dia_anterior_dt.date(), fin_turno_anterior)
                
                # Si el turno termina después de medianoche, ajustar al día siguiente
                inicio_turno_anterior = horarios_turnos[turno_anterior].get('inicio', fin_turno_anterior)
                if fin_turno_anterior < inicio_turno_anterior:
                    fin_turno_anterior_dt += timedelta(days=1)
                
                # Calcular horas entre fin del turno anterior e inicio del turno actual
                horas_entre_turnos = (inicio_turno_actual_dt - fin_turno_anterior_dt).total_seconds() / 3600
                
                if horas_entre_turnos < 12:
                    return False
    
    # VALIDACIÓN 2: Verificar turno del día siguiente (si es día regular)
    # Debe haber 12 horas desde la hora final del turno que se intenta asignar hasta la hora inicial del turno futuro regular
    # IMPORTANTE: Si el turno actual termina al día siguiente (como T3 noche), debemos verificar
    # el día en que termina el turno (que puede ser el mismo día que inicia el turno siguiente)
    
    # Obtener la fecha en que termina el turno actual
    fecha_fin_turno_actual = fin_turno_actual_dt.date()
    fecha_fin_turno_actual_str = fecha_fin_turno_actual.strftime('%Y-%m-%d')
    
    # Verificar si el empleado tiene un turno asignado el día en que termina el turno actual (regular)
    # Esto es importante para turnos nocturnos que terminan al día siguiente
    if asignaciones_futuras_regulares:
        if empleado in asignaciones_futuras_regulares:
            # Verificar primero el día en que termina el turno actual (puede ser el mismo día o el siguiente)
            if fecha_fin_turno_actual_str in asignaciones_futuras_regulares[empleado]:
                turno_siguiente = asignaciones_futuras_regulares[empleado][fecha_fin_turno_actual_str]
                
                if turno_siguiente and turno_siguiente != 'DES' and turno_siguiente in horarios_turnos:
                    inicio_turno_siguiente = horarios_turnos[turno_siguiente].get('inicio')
                    jornada_turno_siguiente = normalizar_jornada(horarios_turnos[turno_siguiente].get('jornada', ''))
                    
                    # Si no hay horario de inicio, usar horario por defecto según jornada
                    if not inicio_turno_siguiente:
                        from datetime import time as time_class
                        
                        if jornada_turno_siguiente == 'noche':
                            inicio_turno_siguiente = time_class(20, 0)
                        elif jornada_turno_siguiente in ['manana', 'dia']:
                            inicio_turno_siguiente = time_class(6, 0)
                        elif jornada_turno_siguiente == 'tarde':
                            inicio_turno_siguiente = time_class(14, 0)
                        else:
                            # Si no se puede determinar, no validar
                            inicio_turno_siguiente = None
                    
                    # Calcular datetime de inicio del turno siguiente (regular)
                    if inicio_turno_siguiente:
                        inicio_turno_siguiente_dt = datetime.combine(fecha_fin_turno_actual, inicio_turno_siguiente)
                        
                        # Calcular horas entre fin del turno actual (que se intenta asignar) e inicio del turno siguiente (regular)
                        # fin_turno_actual_dt ya está calculado arriba y representa la hora final del turno que se intenta asignar
                        horas_entre_turnos = (inicio_turno_siguiente_dt - fin_turno_actual_dt).total_seconds() / 3600
                        
                        if horas_entre_turnos < 12:
                            return False
            else:
                # Si no hay turno el día en que termina, verificar el día siguiente (por si acaso)
                dia_siguiente_dt = fecha_dt + timedelta(days=1)
                dia_siguiente_str = dia_siguiente_dt.strftime('%Y-%m-%d')
                if dia_siguiente_str in asignaciones_futuras_regulares[empleado]:
                    turno_siguiente = asignaciones_futuras_regulares[empleado][dia_siguiente_str]
                    if turno_siguiente and turno_siguiente != 'DES' and turno_siguiente in horarios_turnos:
                        inicio_turno_siguiente = horarios_turnos[turno_siguiente].get('inicio')
                        jornada_turno_siguiente = normalizar_jornada(horarios_turnos[turno_siguiente].get('jornada', ''))
                        
                        # Si no hay horario de inicio, usar horario por defecto según jornada
                        if not inicio_turno_siguiente:
                            from datetime import time as time_class
                            
                            if jornada_turno_siguiente == 'noche':
                                inicio_turno_siguiente = time_class(20, 0)
                            elif jornada_turno_siguiente in ['manana', 'dia']:
                                inicio_turno_siguiente = time_class(6, 0)
                            elif jornada_turno_siguiente == 'tarde':
                                inicio_turno_siguiente = time_class(14, 0)
                            else:
                                # Si no se puede determinar, no validar
                                inicio_turno_siguiente = None
                        
                        if inicio_turno_siguiente:
                            inicio_turno_siguiente_dt = datetime.combine(dia_siguiente_dt.date(), inicio_turno_siguiente)
                            horas_entre_turnos = (inicio_turno_siguiente_dt - fin_turno_actual_dt).total_seconds() / 3600
                            if horas_entre_turnos < 12:
                                return False
    
    return True


def asignar_turnos_finesemana(
    list_empleados: list,
    turnos_finesemana: dict,
    dias_festivos: list,
    fecha_inicio: str,
    fecha_fin: str,
    cargo: str,
    grupo: str,
    horarios_turnos: dict,
    scoring_finesemana: dict,
    asignaciones_futuras_regulares: dict = None,
    asignaciones_previas: dict = None
) -> pd.DataFrame:
    """
    Asigna turnos para días especiales (Sábados, Domingos, Festivos) siguiendo jerarquía de prioridades.
    
    Nivel 1: Dotación exacta (hard constraint)
    Nivel 2: Restricción 24h (hard constraint) + Descanso fin de semana (hard constraint)
    Nivel 3: Equidad (soft constraint)
    
    Reglas de descanso fin de semana:
    - Un empleado debe descansar al menos un día del fin de semana (sábado o domingo)
    - Si trabaja el sábado, no puede trabajar el domingo de la misma semana
    - Si trabaja el domingo, no puede trabajar el sábado de la misma semana
    
    Args:
        list_empleados: Lista de códigos de empleados
        turnos_finesemana: Diccionario con estructura {sabado: {fecha: [{turno, cantidad}]}, ...}
        dias_festivos: Lista de fechas festivas en formato 'YYYY-MM-DD'
        fecha_inicio: Fecha de inicio en formato 'YYYY-MM-DD'
        fecha_fin: Fecha de fin en formato 'YYYY-MM-DD'
        cargo: Cargo/especialidad
        grupo: Grupo
        horarios_turnos: Diccionario con horarios {turno: {'inicio': time, 'fin': time, 'jornada': str}}
        scoring_finesemana: Diccionario con scoring {empleado_id: {'score': float, 'asignaciones_finesemana': int}}
        asignaciones_futuras_regulares: Diccionario {empleado_id: {fecha_str: turno}} con asignaciones futuras de días regulares
    
    Returns:
        pd.DataFrame: DataFrame con columnas ['Día', 'Turno', 'Empleado']
    """
    fecha_inicio_dt = datetime.strptime(fecha_inicio, '%Y-%m-%d')
    fecha_fin_dt = datetime.strptime(fecha_fin, '%Y-%m-%d')
    
    # Pesos de scoring (deben coincidir con calcular_scoring_finesemana)
    PESOS_SCORING = {
        'sabado_dia': 3,
        'sabado_noche': 5,
        'domingo_dia': 4,
        'festivo_dia': 4,
        'festivo_noche': 2
    }
    
    # Convertir empleados a enteros
    list_empleados_int = [int(emp) for emp in list_empleados]
    
    # Estructura para rastrear asignaciones previas (para restricción 24h)
    # Si se proporcionan asignaciones_previas, usarlas; si no, inicializar vacías
    if asignaciones_previas is None:
        asignaciones_previas = {emp: {} for emp in list_empleados_int}
    else:
        # Asegurar que todos los empleados estén en el diccionario
        for emp in list_empleados_int:
            if emp not in asignaciones_previas:
                asignaciones_previas[emp] = {}
    
    # Estructura para rastrear asignaciones de fin de semana por semana
    # {empleado_id: {semana_iso: {'sabado': fecha_str o None, 'domingo': fecha_str o None}}}
    asignaciones_finesemana_por_semana = {emp: {} for emp in list_empleados_int}
    
    # Lista para almacenar resultados
    resultados = []
    
    # Lista para almacenar errores de asignación
    errores_asignacion = []
    
    # Obtener configuraciones por fecha
    # Manejar tanto la estructura nueva (por_fecha) como la antigua
    turnos_sabado_por_fecha = {}
    turnos_domingo_por_fecha = {}
    turnos_festivo_por_fecha = {}
    
    if isinstance(turnos_finesemana, dict):
        # Verificar si viene la estructura nueva en 'por_fecha'
        if 'por_fecha' in turnos_finesemana and isinstance(turnos_finesemana['por_fecha'], dict):
            turnos_sabado_por_fecha = turnos_finesemana['por_fecha'].get('sabado', {})
            turnos_domingo_por_fecha = turnos_finesemana['por_fecha'].get('domingo', {})
            turnos_festivo_por_fecha = turnos_finesemana['por_fecha'].get('festivo', {})
        else:
            # Intentar usar la estructura nueva directamente
            sabado_data = turnos_finesemana.get('sabado', {})
            domingo_data = turnos_finesemana.get('domingo', {})
            festivo_data = turnos_finesemana.get('festivo', {})
            
            # Si son diccionarios, usarlos directamente
            if isinstance(sabado_data, dict):
                turnos_sabado_por_fecha = sabado_data
            if isinstance(domingo_data, dict):
                turnos_domingo_por_fecha = domingo_data
            if isinstance(festivo_data, dict):
                turnos_festivo_por_fecha = festivo_data
            # Si son listas (estructura antigua), dejarlos como diccionarios vacíos
            # porque no tenemos información por fecha en la estructura antigua
    
    # Función auxiliar para procesar un día especial
    def procesar_dia_especial(fecha_dt, fecha_str, tipo_dia, turnos_config, es_sabado, es_domingo):
        """Procesa la asignación de turnos para un día especial específico"""
        # Agrupar turnos por jornada para cumplir dotación exacta
        turnos_por_jornada = {}
        for turno_data in turnos_config:
            turno = turno_data.get('turno', '').strip()
            cantidad = turno_data.get('cantidad', 0)
            
            if not turno or cantidad == 0:
                continue
            
            # Obtener jornada del turno
            jornada = ''
            if turno in horarios_turnos:
                jornada_raw = horarios_turnos[turno].get('jornada', '')
                jornada = normalizar_jornada(jornada_raw)
            
            if jornada not in turnos_por_jornada:
                turnos_por_jornada[jornada] = []
            turnos_por_jornada[jornada].append({
                'turno': turno,
                'cantidad': cantidad
            })
        
        # Para cada jornada requerida, asignar empleados
        # Ordenar jornadas para procesar primero "noche", luego las demás
        jornadas_ordenadas = list(turnos_por_jornada.items())
        
        def ordenar_jornadas(item):
            jornada, _ = item
            if jornada == 'noche':
                return (0, jornada)  # Prioridad 0 para noche
            else:
                return (1, jornada)  # Prioridad 1 para las demás
        
        jornadas_ordenadas.sort(key=ordenar_jornadas)
        
        for jornada, turnos_jornada in jornadas_ordenadas:
            # Calcular cantidad total requerida para esta jornada
            cantidad_total = sum(t.get('cantidad', 0) for t in turnos_jornada)
            
            if cantidad_total == 0:
                continue
            
            log_print(f"\n📅 Día Especial: {fecha_str} ({tipo_dia}) - Jornada: {jornada} - Cantidad requerida: {cantidad_total}", 'dias_especiales')
            
            # NIVEL 1: Filtrar candidatos disponibles (todos los empleados inicialmente)
            candidatos_disponibles = list_empleados_int.copy()
            
            # NIVEL 2: Aplicar restricción de 24 horas y regla de descanso fin de semana
            candidatos_validos = []
            empleados_excluidos = []  # Lista para trackear empleados excluidos y razones
            
            # Convertir fecha_str a datetime para cálculos
            fecha_dt_calc = datetime.strptime(fecha_str, '%Y-%m-%d')
            
            for empleado in candidatos_disponibles:
                razon_exclusion = None
                
                # Verificar que el empleado no tenga ya un turno asignado en esta fecha
                # Cada técnico solo puede tener un turno por día
                if empleado in asignaciones_previas and fecha_str in asignaciones_previas[empleado]:
                    turno_existente = asignaciones_previas[empleado][fecha_str]
                    razon_exclusion = f"Ya tiene turno asignado: {turno_existente}"
                    empleados_excluidos.append({'empleado': empleado, 'razon': razon_exclusion})
                    continue
                
                # ========================================================================
                # RESTRICCIÓN ESPECIAL: Si el período empieza en día especial y el día
                # anterior también es especial, solo puede trabajar un empleado si NO
                # trabajó en el día especial anterior (fuera del período)
                # ========================================================================
                # Verificar si este es el primer día del período
                es_primer_dia_periodo = (fecha_str == fecha_inicio)
                
                if es_primer_dia_periodo:
                    # Calcular el día anterior
                    dia_anterior_dt = fecha_dt_calc - timedelta(days=1)
                    dia_anterior_str = dia_anterior_dt.strftime('%Y-%m-%d')
                    
                    # Verificar si el día anterior también es especial
                    es_dia_anterior_especial = es_dia_especial(dia_anterior_str, dias_festivos)
                    
                    if es_dia_anterior_especial:
                        # Verificar si el empleado trabajó el día anterior
                        tiene_turno_dia_anterior = empleado in asignaciones_previas and dia_anterior_str in asignaciones_previas[empleado]
                        turno_dia_anterior = asignaciones_previas[empleado].get(dia_anterior_str) if tiene_turno_dia_anterior else None
                        
                        if tiene_turno_dia_anterior and turno_dia_anterior and turno_dia_anterior != 'DES':
                            # El empleado trabajó el día especial anterior, debe ser excluido
                            razon_exclusion = f"Trabajó el día especial anterior ({dia_anterior_str}) con turno {turno_dia_anterior}. No puede trabajar dos días especiales consecutivos al inicio del período"
                            empleados_excluidos.append({'empleado': empleado, 'razon': razon_exclusion})
                            continue
                
                # Verificar restricción de 12 horas para días especiales
                puede_trabajar = True
                turno_bloqueado = None
                razon_12h = None
                
                # Verificar si tiene turno el día anterior
                dia_anterior_str = (fecha_dt_calc - timedelta(days=1)).strftime('%Y-%m-%d')
                tiene_turno_anterior = empleado in asignaciones_previas and dia_anterior_str in asignaciones_previas[empleado]
                turno_anterior = asignaciones_previas[empleado].get(dia_anterior_str) if tiene_turno_anterior else None
                
                # Verificar si tiene turno futuro regular
                # Si el turno es nocturno, termina al día siguiente; si no, termina el mismo día
                if jornada == 'noche':
                    fecha_fin_turno_actual = fecha_dt_calc + timedelta(days=1)
                else:
                    fecha_fin_turno_actual = fecha_dt_calc
                
                fecha_fin_str = fecha_fin_turno_actual.strftime('%Y-%m-%d')
                tiene_turno_futuro = asignaciones_futuras_regulares and empleado in asignaciones_futuras_regulares and fecha_fin_str in asignaciones_futuras_regulares[empleado]
                turno_futuro = asignaciones_futuras_regulares[empleado].get(fecha_fin_str) if tiene_turno_futuro else None
                
                # ========================================================================
                # RESTRICCIÓN ESPECIAL: Si el día especial requiere jornada nocturna,
                # SOLO pueden participar empleados que tienen jornada nocturna el día regular siguiente
                # IMPORTANTE: Esta restricción SOLO aplica si el día siguiente es un día REGULAR
                # (no aplica si el día siguiente es también un día especial, como sábado -> domingo)
                # ========================================================================
                if jornada == 'noche':
                    # Verificar si el día siguiente es un día regular (no especial)
                    es_dia_siguiente_regular = not es_dia_especial(fecha_fin_str, dias_festivos)
                    
                    if es_dia_siguiente_regular:
                        # Solo aplicar la restricción si el día siguiente es regular
                        if tiene_turno_futuro and turno_futuro and turno_futuro != 'DES':
                            if turno_futuro in horarios_turnos:
                                jornada_futuro = normalizar_jornada(horarios_turnos[turno_futuro].get('jornada', ''))
                                if jornada_futuro != 'noche':
                                    # El empleado NO tiene jornada nocturna el día siguiente, debe ser excluido
                                    razon_exclusion = f"No tiene jornada nocturna el día regular siguiente ({fecha_fin_str}): tiene {jornada_futuro} (turno {turno_futuro})"
                                    empleados_excluidos.append({'empleado': empleado, 'razon': razon_exclusion})
                                    continue
                            else:
                                # No se puede determinar la jornada del turno futuro, excluir por seguridad
                                razon_exclusion = f"No se puede determinar jornada del turno futuro {turno_futuro} el día {fecha_fin_str}"
                                empleados_excluidos.append({'empleado': empleado, 'razon': razon_exclusion})
                                continue
                        elif not tiene_turno_futuro:
                            # Si no tiene turno asignado el día siguiente, también debe ser excluido
                            # (porque no sabemos qué jornada tendrá y no podemos validar)
                            razon_exclusion = f"No tiene turno asignado el día regular siguiente ({fecha_fin_str}) para validar jornada nocturna"
                            empleados_excluidos.append({'empleado': empleado, 'razon': razon_exclusion})
                            continue
                    # Si el día siguiente es especial (ej: sábado -> domingo), NO aplicar esta restricción
                
                for turno_data in turnos_jornada:
                    turno = turno_data.get('turno', '')
                    if not aplicar_restriccion_12h_dias_especiales(
                        empleado, fecha_str, turno, horarios_turnos, 
                        asignaciones_previas, 
                        asignaciones_futuras_regulares=asignaciones_futuras_regulares,
                        dias_festivos=dias_festivos
                    ):
                        puede_trabajar = False
                        turno_bloqueado = turno
                        
                        # Determinar razón específica
                        if tiene_turno_anterior and turno_anterior and turno_anterior != 'DES':
                            razon_12h = f"No cumple restricción de 12 horas: turno anterior {turno_anterior} del día {dia_anterior_str} muy cercano"
                        elif tiene_turno_futuro and turno_futuro:
                            razon_12h = f"No cumple restricción de 12 horas: turno futuro {turno_futuro} del día {fecha_fin_str} muy cercano"
                        else:
                            razon_12h = f"No cumple restricción de 12 horas para el turno {turno_bloqueado}"
                        break
                
                if not puede_trabajar:
                    empleados_excluidos.append({'empleado': empleado, 'razon': razon_12h})
                    continue
                
                # Verificar regla de descanso fin de semana (al menos un día libre entre sábado y domingo)
                if puede_trabajar and (es_sabado or es_domingo):
                    # Calcular semana ISO (año, semana)
                    semana_iso = fecha_dt_calc.isocalendar()  # Retorna (año, semana, día_semana)
                    semana_key = f"{semana_iso[0]}-W{semana_iso[1]:02d}"
                    
                    # Inicializar estructura de semana si no existe
                    if semana_key not in asignaciones_finesemana_por_semana[empleado]:
                        asignaciones_finesemana_por_semana[empleado][semana_key] = {
                            'sabado': None,
                            'domingo': None
                        }
                    
                    semana_data = asignaciones_finesemana_por_semana[empleado][semana_key]
                    
                    # Si es sábado, verificar que no haya trabajado el domingo de esa semana
                    if es_sabado:
                        if semana_data['domingo'] is not None:
                            puede_trabajar = False
                            razon_exclusion = f"Ya trabajó el domingo {semana_data['domingo']} de la misma semana"
                    
                    # Si es domingo, verificar que no haya trabajado el sábado de esa semana
                    elif es_domingo:
                        if semana_data['sabado'] is not None:
                            puede_trabajar = False
                            razon_exclusion = f"Ya trabajó el sábado {semana_data['sabado']} de la misma semana"
                
                if puede_trabajar:
                    candidatos_validos.append(empleado)
                elif razon_exclusion:
                    empleados_excluidos.append({'empleado': empleado, 'razon': razon_exclusion})
            
            # Mostrar empleados excluidos en los logs
            if empleados_excluidos:
                log_print(f"  ⚠️ Empleados excluidos de candidatos ({len(empleados_excluidos)}):", 'dias_especiales')
                for excluido in empleados_excluidos:
                    log_print(f"     ❌ Empleado {excluido['empleado']}: {excluido['razon']}", 'dias_especiales')
            
            # Verificar si hay suficientes candidatos
            if len(candidatos_validos) < cantidad_total:
                error_msg = f"❌ ERROR: No hay suficientes empleados disponibles para {fecha_str} ({tipo_dia}), jornada {jornada}"
                log_print(f"  {error_msg}", 'dias_especiales')
                log_print(f"     📊 Requeridos: {cantidad_total}, Disponibles: {len(candidatos_validos)}, Faltan: {cantidad_total - len(candidatos_validos)}", 'dias_especiales')
                
                # Mostrar información detallada sobre candidatos disponibles
                if candidatos_validos:
                    log_print(f"     ✅ Empleados disponibles ({len(candidatos_validos)}): {candidatos_validos}", 'dias_especiales')
                else:
                    log_print(f"     ⚠️ No hay empleados disponibles", 'dias_especiales')
                
                # Mostrar resumen de razones de exclusión
                razones_exclusion = {}
                for excluido in empleados_excluidos:
                    razon = excluido['razon']
                    if razon not in razones_exclusion:
                        razones_exclusion[razon] = []
                    razones_exclusion[razon].append(excluido['empleado'])
                
                log_print(f"     📋 Resumen de exclusiones:", 'dias_especiales')
                for razon, empleados in razones_exclusion.items():
                    log_print(f"        • {razon}: {len(empleados)} empleado(s) - {empleados[:10]}{'...' if len(empleados) > 10 else ''}", 'dias_especiales')
                
                log_print(f"     💡 SUGERENCIAS:", 'dias_especiales')
                log_print(f"        - Revisar restricciones de 12 horas que pueden estar bloqueando empleados", 'dias_especiales')
                log_print(f"        - Verificar reglas de descanso de fin de semana", 'dias_especiales')
                log_print(f"        - Considerar ajustar la cantidad requerida o el período de asignación", 'dias_especiales')
                log_print(f"     ⏭️ Continuando con el siguiente día...", 'dias_especiales')
                
                # Agregar error estructurado a la lista de errores
                error_info = {
                    'fecha': fecha_str,
                    'tipo_dia': tipo_dia,
                    'jornada': jornada,
                    'requeridos': cantidad_total,
                    'disponibles': len(candidatos_validos),
                    'faltan': cantidad_total - len(candidatos_validos),
                    'empleados_disponibles': candidatos_validos.copy() if candidatos_validos else [],
                    'razones_exclusion': {razon: len(empleados) for razon, empleados in razones_exclusion.items()},
                    'mensaje': f"No hay suficientes empleados disponibles. Requeridos: {cantidad_total}, Disponibles: {len(candidatos_validos)}, Faltan: {cantidad_total - len(candidatos_validos)}"
                }
                errores_asignacion.append(error_info)
                
                # Continuar con el siguiente día sin asignar este turno
                continue
            
            # NIVEL 3: Seleccionar empleados con menor score (equidad)
            # Ordenar candidatos por score (menor primero)
            candidatos_con_score = [
                (emp, scoring_finesemana.get(emp, {}).get('score', 0.0))
                for emp in candidatos_validos
            ]
            candidatos_con_score.sort(key=lambda x: x[1])  # Ordenar por score
            
            # Mostrar scores de candidatos
            log_print(f"  📊 Scores de candidatos:", 'dias_especiales')
            for emp, score in candidatos_con_score:
                score_info = scoring_finesemana.get(emp, {})
                score_total = score_info.get('score_total', 0.0)
                fines_semana_validos = score_info.get('fines_semana_validos', 0)
                if fines_semana_validos > 0:
                    log_print(f"     Empleado {emp}: Suma={score_total:.2f} ÷ {fines_semana_validos} = Score {score:.2f}", 'dias_especiales')
                else:
                    log_print(f"     Empleado {emp}: Suma={score_total:.2f} ÷ {fines_semana_validos} = Score {score:.2f}", 'dias_especiales')
            
            # Seleccionar los N empleados con menor score
            empleados_seleccionados = [emp for emp, _ in candidatos_con_score[:cantidad_total]]
            
            log_print(f"  ✅ Empleados seleccionados: {empleados_seleccionados}", 'dias_especiales')
            
            # Asignar turnos a los empleados seleccionados
            # Distribuir los turnos de esta jornada entre los empleados seleccionados
            turno_idx = 0
            for empleado in empleados_seleccionados:
                # Asignar el turno correspondiente
                turno_asignado = turnos_jornada[turno_idx % len(turnos_jornada)]['turno']
                
                resultados.append({
                    'Día': fecha_str,
                    'Turno': turno_asignado,
                    'Empleado': empleado
                })
                
                # Actualizar asignaciones previas para restricción 24h
                asignaciones_previas[empleado][fecha_str] = turno_asignado
                
                # Actualizar rastreo de asignaciones de fin de semana por semana
                if es_sabado or es_domingo:
                    semana_iso = fecha_dt_calc.isocalendar()
                    semana_key = f"{semana_iso[0]}-W{semana_iso[1]:02d}"
                    
                    if semana_key not in asignaciones_finesemana_por_semana[empleado]:
                        asignaciones_finesemana_por_semana[empleado][semana_key] = {
                            'sabado': None,
                            'domingo': None
                        }
                    
                    if es_sabado:
                        asignaciones_finesemana_por_semana[empleado][semana_key]['sabado'] = fecha_str
                    elif es_domingo:
                        asignaciones_finesemana_por_semana[empleado][semana_key]['domingo'] = fecha_str
                
                # Actualizar scoring (aumentar score del empleado)
                if empleado in scoring_finesemana:
                    # Determinar peso según tipo de día y jornada usando PESOS_SCORING
                    if tipo_dia == 'sabado' and jornada == 'noche':
                        peso = PESOS_SCORING['sabado_noche']
                    elif tipo_dia == 'sabado':
                        peso = PESOS_SCORING['sabado_dia']
                    elif tipo_dia == 'domingo':
                        # Solo contar domingos con jornada de día
                        if jornada in ['dia', 'manana', 'tarde']:
                            peso = PESOS_SCORING['domingo_dia']
                        else:
                            peso = 0  # Domingo noche no se cuenta
                    elif tipo_dia == 'festivo':
                        # Contar festivos según jornada
                        if jornada in ['dia', 'manana', 'tarde']:
                            peso = PESOS_SCORING['festivo_dia']
                        elif jornada == 'noche':
                            peso = PESOS_SCORING['festivo_noche']
                        else:
                            peso = 0
                    else:
                        peso = 0  # Default (no debería llegar aquí)
                    
                    if peso > 0:  # Solo actualizar si el peso es mayor a 0
                        score_anterior = scoring_finesemana[empleado]['score']
                        # Actualizar suma total
                        if 'score_total' not in scoring_finesemana[empleado]:
                            scoring_finesemana[empleado]['score_total'] = 0.0
                        scoring_finesemana[empleado]['score_total'] += peso
                        scoring_finesemana[empleado]['asignaciones_finesemana'] += 1
                        
                        # Recalcular score promedio (fines_semana_validos se actualizará al final del día)
                        fines_semana_validos = scoring_finesemana[empleado].get('fines_semana_validos', 0)
                        # Temporalmente usar fines_semana_validos + 1 para el cálculo (se sumará al final)
                        fines_semana_validos_temp = fines_semana_validos + 1 if fecha_dt_calc > fecha_inicio_dt else fines_semana_validos
                        if fines_semana_validos_temp > 0:
                            score_nuevo = scoring_finesemana[empleado]['score_total'] / fines_semana_validos_temp
                        else:
                            score_nuevo = scoring_finesemana[empleado]['score_total']
                        scoring_finesemana[empleado]['score'] = score_nuevo
                        
                        suma_nueva = scoring_finesemana[empleado]['score_total']
                        log_print(f"     → Empleado {empleado}: Suma {suma_nueva - peso:.2f} → {suma_nueva:.2f} (+{peso}) ÷ {fines_semana_validos_temp} = Score {score_anterior:.2f} → {score_nuevo:.2f}", 'dias_especiales')
                
                turno_idx += 1
        
        # Después de procesar este día, sumar 1 a fines_semana_validos para todos
        # Solo si NO es el primer día (fecha_inicio), porque el primer día aún no ha "pasado"
        if fecha_dt_calc > fecha_inicio_dt:
            for emp in scoring_finesemana.keys():
                if 'fines_semana_validos' not in scoring_finesemana[emp]:
                    scoring_finesemana[emp]['fines_semana_validos'] = 0
                scoring_finesemana[emp]['fines_semana_validos'] += 1
                # Recalcular score para todos los empleados
                if scoring_finesemana[emp]['fines_semana_validos'] > 0:
                    scoring_finesemana[emp]['score'] = scoring_finesemana[emp].get('score_total', 0.0) / scoring_finesemana[emp]['fines_semana_validos']
                else:
                    scoring_finesemana[emp]['score'] = scoring_finesemana[emp].get('score_total', 0.0)
    
    # Recopilar todos los días especiales y organizarlos según el nuevo orden
    # 1. Agrupar sábados y domingos por fin de semana (semana ISO)
    # 2. Agrupar festivos continuos (adyacentes) a fines de semana con el fin de semana correspondiente
    # 3. Ordenar fines de semana cronológicamente (del más antiguo al más reciente)
    # 4. Dentro de cada agrupación, procesar primero el día más reciente y luego el más antiguo
    # 5. Procesar festivos no agrupados en orden cronológico (después de los fines de semana)
    
    # Diccionario para agrupar fines de semana: {semana_key: {'sabado': ..., 'domingo': ..., 'festivos': [...]}}
    fines_semana_agrupados = {}
    festivos_no_agrupados = []
    
    # Primero, recopilar todos los días especiales
    fecha_actual = fecha_inicio_dt
    while fecha_actual <= fecha_fin_dt:
        fecha_str = fecha_actual.strftime('%Y-%m-%d')
        dia_semana = fecha_actual.weekday()  # 0=Lunes, 5=Sábado, 6=Domingo
        
        es_festivo = dias_festivos and fecha_str in dias_festivos
        es_sabado = dia_semana == 5
        es_domingo = dia_semana == 6
        
        # Determinar qué configuración usar
        turnos_config = None
        tipo_dia = None
        
        if es_festivo:
            turnos_config = turnos_festivo_por_fecha.get(fecha_str, [])
            tipo_dia = 'festivo'
        elif es_sabado:
            turnos_config = turnos_sabado_por_fecha.get(fecha_str, [])
            tipo_dia = 'sabado'
        elif es_domingo:
            turnos_config = turnos_domingo_por_fecha.get(fecha_str, [])
            tipo_dia = 'domingo'
        
        if turnos_config:
            if es_sabado or es_domingo:
                # Agrupar por semana ISO
                semana_iso = fecha_actual.isocalendar()
                semana_key = (semana_iso[0], semana_iso[1])  # (año, semana)
                
                if semana_key not in fines_semana_agrupados:
                    fines_semana_agrupados[semana_key] = {
                        'sabado': None,
                        'domingo': None,
                        'festivos': []
                    }
                
                if es_sabado:
                    fines_semana_agrupados[semana_key]['sabado'] = (fecha_actual, fecha_str, turnos_config, tipo_dia, es_sabado, es_domingo)
                elif es_domingo:
                    fines_semana_agrupados[semana_key]['domingo'] = (fecha_actual, fecha_str, turnos_config, tipo_dia, es_sabado, es_domingo)
            elif es_festivo:
                # Guardar temporalmente para procesar después
                festivos_no_agrupados.append((fecha_actual, fecha_str, turnos_config, tipo_dia, False, False))
        
        fecha_actual += timedelta(days=1)
    
    # Ahora, identificar festivos continuos a fines de semana y agruparlos
    # Un festivo es continuo si:
    # - Es viernes (día anterior al sábado) y hay sábado al día siguiente
    # - Es lunes (día siguiente al domingo) y hay domingo el día anterior
    festivos_para_agrupar = []
    for festivo_data in festivos_no_agrupados:
        fecha_dt, fecha_str, turnos_config, tipo_dia, es_sabado, es_domingo = festivo_data
        dia_semana = fecha_dt.weekday()
        semana_iso = fecha_dt.isocalendar()
        semana_key = (semana_iso[0], semana_iso[1])
        
        es_viernes = dia_semana == 4
        es_lunes = dia_semana == 0
        
        agrupado = False
        
        # Verificar si es viernes y hay sábado al día siguiente
        if es_viernes:
            dia_siguiente = fecha_dt + timedelta(days=1)
            dia_siguiente_str = dia_siguiente.strftime('%Y-%m-%d')
            # Verificar si el día siguiente es sábado y está en la agrupación
            semana_siguiente_iso = dia_siguiente.isocalendar()
            semana_siguiente_key = (semana_siguiente_iso[0], semana_siguiente_iso[1])
            if semana_siguiente_key in fines_semana_agrupados:
                if fines_semana_agrupados[semana_siguiente_key]['sabado'] is not None:
                    sabado_data = fines_semana_agrupados[semana_siguiente_key]['sabado']
                    sabado_str = sabado_data[1]
                    if sabado_str == dia_siguiente_str:
                        fines_semana_agrupados[semana_siguiente_key]['festivos'].append(festivo_data)
                        agrupado = True
        
        # Verificar si es lunes y hay domingo el día anterior
        if es_lunes and not agrupado:
            dia_anterior = fecha_dt - timedelta(days=1)
            dia_anterior_str = dia_anterior.strftime('%Y-%m-%d')
            # Verificar si el día anterior es domingo y está en la agrupación
            semana_anterior_iso = dia_anterior.isocalendar()
            semana_anterior_key = (semana_anterior_iso[0], semana_anterior_iso[1])
            if semana_anterior_key in fines_semana_agrupados:
                if fines_semana_agrupados[semana_anterior_key]['domingo'] is not None:
                    domingo_data = fines_semana_agrupados[semana_anterior_key]['domingo']
                    domingo_str = domingo_data[1]
                    if domingo_str == dia_anterior_str:
                        fines_semana_agrupados[semana_anterior_key]['festivos'].append(festivo_data)
                        agrupado = True
        
        # Si no se agrupó, se procesará después como festivo independiente
        if not agrupado:
            festivos_para_agrupar.append(festivo_data)
    
    # Actualizar lista de festivos no agrupados
    festivos_no_agrupados = festivos_para_agrupar
    
    # Ordenar fines de semana cronológicamente (del más antiguo al más reciente)
    # La clave es (año, semana), así que sorted() los ordenará correctamente
    fines_semana_ordenados = sorted(fines_semana_agrupados.items(), key=lambda x: x[0])
    
    # Procesar fines de semana en orden cronológico (del más antiguo al más reciente)
    # Dentro de cada agrupación: primero festivos, luego domingo, luego sábado
    # Dentro de cada día, primero jornada noche
    for semana_key, dias_semana in fines_semana_ordenados:
        # Recopilar todos los días de esta agrupación en el orden: festivos, domingo, sábado
        dias_agrupacion = []
        
        # Agregar festivos agrupados primero
        dias_agrupacion.extend(dias_semana['festivos'])
        
        # Agregar domingo después
        if dias_semana['domingo'] is not None:
            dias_agrupacion.append(dias_semana['domingo'])
        
        # Agregar sábado al final
        if dias_semana['sabado'] is not None:
            dias_agrupacion.append(dias_semana['sabado'])
        
        # NO ordenar por fecha - mantener orden: festivos, domingo, sábado
        
        # Procesar cada día de la agrupación en orden (festivos, domingo, sábado)
        # Cada día procesará primero su jornada "noche" gracias a la modificación en procesar_dia_especial
        for fecha_dt, fecha_str, turnos_config, tipo_dia, es_sabado, es_domingo in dias_agrupacion:
            procesar_dia_especial(fecha_dt, fecha_str, tipo_dia, turnos_config, es_sabado, es_domingo)
    
    # Procesar festivos no agrupados en orden cronológico (del más antiguo al más reciente)
    festivos_no_agrupados.sort(key=lambda x: x[0])  # Ordenar por fecha
    for fecha_dt, fecha_str, turnos_config, tipo_dia, es_sabado, es_domingo in festivos_no_agrupados:
        procesar_dia_especial(fecha_dt, fecha_str, tipo_dia, turnos_config, es_sabado, es_domingo)
    
    # Convertir a DataFrame
    if not resultados:
        df_resultados = pd.DataFrame(columns=['Día', 'Turno', 'Empleado'])
    else:
        df_resultados = pd.DataFrame(resultados)
    
    # Agregar atributo de errores al DataFrame para poder accederlo después
    df_resultados.attrs['errores'] = errores_asignacion
    
    return df_resultados


def calcular_secuencia_madre(secuencia: list, multiplicador: int = 1) -> list:
    """
    Calcula la secuencia madre desde la secuencia proporcionada.
    Si hay multiplicador > 1, elimina duplicados consecutivos.
    Si multiplicador == 1, retorna la secuencia sin cambios.
    
    Args:
        secuencia: Lista de jornadas
        multiplicador: Multiplicador aplicado a la secuencia
        
    Returns:
        list: Secuencia madre (sin duplicados consecutivos)
    """

    print("")
    print("="*80)
    print("=== (calcular_secuencia_madre) Inicio de la función calcular_secuencia_madre ===")
    print("="*80)
    print("")
    print(f"--- (calcular_secuencia_madre) Secuencia: {secuencia}")
    print(f"--- (calcular_secuencia_madre) Multiplicador: {multiplicador}")
    print(f"--- (calcular_secuencia_madre) Longitud secuencia: {len(secuencia)}")
    if multiplicador == 1:
        return secuencia
    
    # Eliminar duplicados consecutivos
    secuencia_madre = []
    for i, jornada in enumerate(secuencia):
        if i == 0 or jornada != secuencia[i - 1]:
            secuencia_madre.append(jornada)
    
    print(f"--- (calcular_secuencia_madre) Secuencia madre: {secuencia_madre}")
    print(f"--- (calcular_secuencia_madre) Longitud secuencia: {len(secuencia)}")
    print(f"--- (calcular_secuencia_madre) Longitud secuencia madre: {len(secuencia_madre)}")
    return secuencia_madre


def buscar_coincidencias_historico(
    dict_resultados: dict,
    list_empleados: list,
    secuencia_mapeada: list,
    secuencia_madre_mapeada: list,
    df_historico: pd.DataFrame,
    empleados_con_bajas_set: set,
    restricciones: dict = None
) -> None:
    """
    Busca coincidencias en el histórico para asignar posiciones a empleados.
    Modifica dict_resultados in-place agregando las asignaciones encontradas.
    
    Args:
        dict_resultados: Diccionario de resultados que se modifica in-place {empleado: posicion}
        list_empleados: Lista de códigos de empleados
        secuencia_mapeada: Secuencia de jornadas normalizada
        secuencia_madre_mapeada: Secuencia madre de jornadas normalizada
        df_historico: DataFrame con el histórico de jornadas trabajadas por empleado
        empleados_con_bajas_set: Set de empleados con bajas (VAC, INC, LIC) a excluir
    """
    len_secuencia_jornadas = len(secuencia_mapeada)
    len_secuencia_madre = len(secuencia_madre_mapeada)
    count = 0

    # Calcular empleados disponibles (excluyendo los que tienen bajas)
    empleados_disponibles = len(list_empleados) - len(empleados_con_bajas_set)
    
    log_print(f'--- (buscar_coincidencias_historico) len_secuencia_jornadas: {len_secuencia_jornadas}', 'dias_regulares')
    log_print(f'--- (buscar_coincidencias_historico) len_list_empleados (total): {len(list_empleados)}', 'dias_regulares')
    log_print(f'--- (buscar_coincidencias_historico) empleados_disponibles (excluyendo bajas): {empleados_disponibles}', 'dias_regulares')

    # Extender la secuencia basándose en empleados DISPONIBLES, no en el total
    while empleados_disponibles > len_secuencia_jornadas:
        count += 1
        len_secuencia_jornadas += len_secuencia_madre

    log_print(f'--- (buscar_coincidencias_historico) count: {count}', 'dias_regulares')
    log_print(f'--- (buscar_coincidencias_historico) len_secuencia_jornadas ajustada: {len_secuencia_jornadas} (para {empleados_disponibles} empleados disponibles)', 'dias_regulares')

    # Validar que df_historico no sea None
    if df_historico is None or df_historico.empty:
        log_print("--- (buscar_coincidencias_historico) df_historico es None o vacío. No se puede procesar la asignación equitativa.", 'dias_regulares')
        # Retornar asignación simple si no hay histórico
        for i, empleado in enumerate(list_empleados):
            if empleado not in dict_resultados:
                dict_resultados[empleado] = i % len(secuencia_mapeada)
        return
    
    # El df_historico ya viene con jornadas desde procesar_historico_por_semana
    # Solo necesitamos prepararlo para la comparación
    primeras_3 = df_historico.iloc[:, :3]  # Empleado, NombreEmpleado, Cargo
    ultimas_columnas = df_historico.iloc[:, -len(secuencia_mapeada):]  # Últimas N semanas
    df_historico_mapeado = pd.concat([primeras_3, ultimas_columnas], axis=1)
    df_historico_mapeado = df_historico_mapeado.set_index(["Empleado", "NombreEmpleado", "Cargo"])

    # Organizar aleatoriamente el DataFrame antes de los bucles
    df_historico_mapeado = df_historico_mapeado.sample(frac=1)
    
    # Excluir empleados que ya fueron asignados por restricciones de acoplamiento
    # Y también excluir empleados con bajas (VAC, INC, LIC)
    # Estos empleados NO deben participar en la búsqueda de coincidencias
    empleados_ya_asignados = set(dict_resultados.keys())
    empleados_ya_asignados.update(empleados_con_bajas_set)  # Agregar empleados con bajas a la lista de excluidos
    
    log_print(f"\n--- (buscar_coincidencias_historico) Total empleados a excluir: {len(empleados_ya_asignados)}", 'dias_regulares')
    log_print(f"--- (buscar_coincidencias_historico)   - Con restricciones de acoplamiento: {len(dict_resultados)}", 'dias_regulares')
    log_print(f"--- (buscar_coincidencias_historico)   - Con bajas (VAC/INC/LIC): {len(empleados_con_bajas_set)}", 'dias_regulares')
    log_print(f"--- (buscar_coincidencias_historico) Empleados a excluir: {sorted(empleados_ya_asignados)}", 'dias_regulares')
    
    if empleados_ya_asignados:
        log_print(f"\n--- (buscar_coincidencias_historico) EXCLUYENDO {len(empleados_ya_asignados)} empleados ya asignados del proceso de búsqueda de coincidencias", 'dias_regulares')
        log_print(f"--- (buscar_coincidencias_historico) Empleados a excluir: {sorted(empleados_ya_asignados)}", 'dias_regulares')
        
        # Filtrar el DataFrame para excluir empleados ya asignados
        indices_a_excluir = []
        empleados_encontrados_en_historico = set()
        for idx in df_historico_mapeado.index:
            empleado_idx = idx[0] if isinstance(idx, tuple) else idx
            # Convertir a entero para comparación
            try:
                empleado_idx_int = int(empleado_idx)
                if empleado_idx_int in empleados_ya_asignados:
                    indices_a_excluir.append(idx)
                    empleados_encontrados_en_historico.add(empleado_idx_int)
            except (ValueError, TypeError):
                # Si no se puede convertir, intentar comparación directa
                if empleado_idx in empleados_ya_asignados:
                    indices_a_excluir.append(idx)
        
        if indices_a_excluir:
            df_historico_mapeado = df_historico_mapeado.drop(indices_a_excluir)
            log_print(f"--- (buscar_coincidencias_historico) ✅ DataFrame filtrado: {len(df_historico_mapeado)} empleados restantes para búsqueda de coincidencias", 'dias_regulares')
            log_print(f"--- (buscar_coincidencias_historico) ✅ Empleados excluidos encontrados en histórico: {len(empleados_encontrados_en_historico)}", 'dias_regulares')
            log_print(f"--- (buscar_coincidencias_historico) Empleados excluidos: {sorted(empleados_encontrados_en_historico)}", 'dias_regulares')
        else:
            log_print(f"--- (buscar_coincidencias_historico) ⚠️ No se encontraron índices para excluir", 'dias_regulares')
            log_print(f"--- (buscar_coincidencias_historico) ⚠️ Empleados a excluir: {sorted(empleados_ya_asignados)}", 'dias_regulares')
            log_print(f"--- (buscar_coincidencias_historico) ⚠️ Primeros 5 índices del histórico: {[idx[0] if isinstance(idx, tuple) else idx for idx in list(df_historico_mapeado.index)[:5]]}", 'dias_regulares')
    else:
        log_print(f"--- (buscar_coincidencias_historico) No hay empleados pre-asignados, todos participarán en la búsqueda de coincidencias", 'dias_regulares')
    
    log_print(f"\n--- (buscar_coincidencias_historico) INICIANDO búsqueda de coincidencias en histórico para {len(df_historico_mapeado)} empleados restantes...", 'dias_regulares')
    
    copy_df_historico_mapeado = df_historico_mapeado.copy()
    value_len_secuencia = len(secuencia_mapeada)
    value_len_ventana = len(secuencia_mapeada)

    log_print('--- (buscar_coincidencias_historico) --------------------------------', 'dias_regulares')
    for i in range(value_len_secuencia):
        log_print(f'--- (buscar_coincidencias_historico) Analisis con ventana de tamaño {value_len_secuencia - i}----------------', 'dias_regulares')

        for pos in range(len_secuencia_jornadas):
            # Excluir posiciones ya ocupadas por restricciones de acoplamiento
            if pos in dict_resultados.values():
                continue
            else:
                log_print(f'--- (buscar_coincidencias_historico) Ventana de posicion {pos}', 'dias_regulares')
                ventana = (secuencia_mapeada * 2)[pos:pos+value_len_ventana]
                log_print(f'--- (buscar_coincidencias_historico) ventana {ventana}', 'dias_regulares')
                
                for row_idx in range(len(copy_df_historico_mapeado)):
                    row_data = copy_df_historico_mapeado.iloc[row_idx]

                    # Convertir los valores de la fila a lista para comparar
                    row_values = row_data.values.tolist()
                    # Normalizar valores de la fila (pueden ser strings o NaN)
                    row_values = [
                        normalizar_jornada(str(val)) if pd.notna(val) and str(val).strip() and str(val) != 'nan' 
                        else 'nan' 
                        for val in row_values
                    ]
                    
                    # Obtener el nombre del empleado desde el índice de la fila
                    empleado = row_data.name[0] if isinstance(row_data.name, tuple) else row_data.name
                    log_print(f'--- (buscar_coincidencias_historico) {empleado} {row_values}', 'dias_regulares')
                    
                    if ventana == row_values:
                        # Obtener el código de empleado del índice
                        empleado_codigo = row_data.name[0] if isinstance(row_data.name, tuple) else row_data.name
                        # Convertir a entero regular de Python
                        empleado_codigo = int(empleado_codigo)
                        
                        # Verificar restricciones: si el empleado tiene jornadas prohibidas,
                        # verificar que la posición no corresponda a una jornada prohibida
                        puede_asignar_posicion = True
                        if restricciones and empleado_codigo in restricciones:
                            restriccion_emp = restricciones[empleado_codigo]
                            jornadas_prohibidas = restriccion_emp.get('jornadas_prohibidas', [])
                            if jornadas_prohibidas:
                                jornadas_prohibidas_normalizadas = [normalizar_jornada(j) for j in jornadas_prohibidas]
                                # Verificar si la jornada en esta posición está prohibida
                                jornada_en_posicion = secuencia_mapeada[pos % len(secuencia_mapeada)]
                                jornada_en_posicion_normalizada = normalizar_jornada(jornada_en_posicion)
                                if jornada_en_posicion_normalizada in jornadas_prohibidas_normalizadas:
                                    puede_asignar_posicion = False
                                    log_print(f'--- (buscar_coincidencias_historico) Empleado {empleado_codigo}: Posición {pos} prohibida (jornada {jornada_en_posicion_normalizada} está prohibida)', 'dias_regulares')
                        
                        if puede_asignar_posicion:
                            if empleado_codigo in dict_resultados.keys():
                                continue
                            else:
                                log_print(f'--- (buscar_coincidencias_historico) Coincidencia encontrada para la ventana {ventana} del empleado {empleado_codigo}', 'dias_regulares')
                                # La posición es en la secuencia de jornadas
                                dict_resultados[empleado_codigo] = pos
                                copy_df_historico_mapeado = copy_df_historico_mapeado.drop(row_data.name)
                                break  # Salir del bucle interno cuando encuentre una coincidencia

        value_len_ventana -= 1
        copy_df_historico_mapeado = copy_df_historico_mapeado.iloc[:, 1:]
    
    if count == 0:
        # Asignar posiciones al azar a empleados no asignados
        # EXCLUIR empleados con bajas (VAC, INC, LIC) de la asignación
        empleados_asignados = set(dict_resultados.keys())
        empleados_asignados.update(empleados_con_bajas_set)  # Incluir empleados con bajas como "ya asignados"
        empleados_no_asignados = [emp for emp in list_empleados if emp not in empleados_asignados]
        posiciones_disponibles = [pos for pos in range(len_secuencia_jornadas) if pos not in dict_resultados.values()]
        
        if empleados_no_asignados and posiciones_disponibles:
            # Mezclar aleatoriamente las posiciones disponibles
            random.shuffle(posiciones_disponibles)
            
            # Asignar posiciones al azar a empleados no asignados (considerando restricciones)
            for i, empleado in enumerate(empleados_no_asignados):
                if i < len(posiciones_disponibles):
                    # Convertir a entero regular de Python
                    empleado_codigo = int(empleado)
                    if empleado_codigo in dict_resultados.keys():
                        continue
                    
                    # Verificar restricciones para esta posición
                    posicion_candidata = posiciones_disponibles[i]
                    puede_asignar = True
                    if restricciones and empleado_codigo in restricciones:
                        restriccion_emp = restricciones[empleado_codigo]
                        jornadas_prohibidas = restriccion_emp.get('jornadas_prohibidas', [])
                        if jornadas_prohibidas:
                            jornadas_prohibidas_normalizadas = [normalizar_jornada(j) for j in jornadas_prohibidas]
                            jornada_en_posicion = secuencia_mapeada[posicion_candidata % len(secuencia_mapeada)]
                            jornada_en_posicion_normalizada = normalizar_jornada(jornada_en_posicion)
                            if jornada_en_posicion_normalizada in jornadas_prohibidas_normalizadas:
                                puede_asignar = False
                    
                    if puede_asignar:
                        dict_resultados[empleado_codigo] = posicion_candidata
                        log_print(f"--- (buscar_coincidencias_historico) Empleado {empleado_codigo} asignado aleatoriamente a posición {posicion_candidata}", 'dias_regulares')
                    else:
                        # Intentar con la siguiente posición disponible
                        for j in range(i+1, len(posiciones_disponibles)):
                            pos_alternativa = posiciones_disponibles[j]
                            jornada_alt = secuencia_mapeada[pos_alternativa % len(secuencia_mapeada)]
                            jornada_alt_normalizada = normalizar_jornada(jornada_alt)
                            if jornada_alt_normalizada not in jornadas_prohibidas_normalizadas:
                                dict_resultados[empleado_codigo] = pos_alternativa
                                log_print(f"--- (buscar_coincidencias_historico) Empleado {empleado_codigo} asignado a posición alternativa {pos_alternativa}", 'dias_regulares')
                                break
        
        log_print(f"--- (buscar_coincidencias_historico) Total empleados asignados: {len(dict_resultados)}", 'dias_regulares')
        log_print(f"--- (buscar_coincidencias_historico) Empleados asignados: {dict_resultados}", 'dias_regulares')

    else: 
        log_print(f'--- (buscar_coincidencias_historico) Analisis para empleados no asignados con ventana de tamaño {value_len_secuencia}----------------', 'dias_regulares')
        empleados_no_asignados = copy_df_historico_mapeado.index.tolist()
        log_print(f'--- (buscar_coincidencias_historico) Empleados no asignados: {empleados_no_asignados}', 'dias_regulares')
        log_print(f'--- (buscar_coincidencias_historico) dict_resultados: {dict_resultados}', 'dias_regulares')

        copy_df_historico_mapeado = df_historico_mapeado.loc[empleados_no_asignados].copy()
        value_len_secuencia = len(secuencia_mapeada)
        value_len_ventana = len(secuencia_mapeada)

        while not copy_df_historico_mapeado.empty:
            
            for pos in range(len_secuencia_jornadas):
                log_print(f'--- (buscar_coincidencias_historico) Ventana de posicion {pos}', 'dias_regulares')
                ventana = (secuencia_mapeada * 2)[pos:pos+value_len_ventana]
                log_print(f'--- (buscar_coincidencias_historico) ventana {ventana}', 'dias_regulares')
                for row_idx in range(len(copy_df_historico_mapeado)):
                    row_data = copy_df_historico_mapeado.iloc[row_idx]
                    # Convertir los valores de la fila a lista para comparar
                    row_values = row_data.values.tolist()
                    # Normalizar valores de la fila
                    row_values = [
                        normalizar_jornada(str(val)) if pd.notna(val) and str(val).strip() and str(val) != 'nan' 
                        else 'nan' 
                        for val in row_values
                    ]
                    log_print(f'--- (buscar_coincidencias_historico) {row_data.name[0]} {row_values}', 'dias_regulares')

                    if ventana == row_values:
                        empleado_codigo = row_data.name[0] if isinstance(row_data.name, tuple) else row_data.name
                        # Convertir a entero regular de Python
                        empleado_codigo = int(empleado_codigo)
                        
                        # Verificar restricciones
                        puede_asignar_posicion = True
                        if restricciones and empleado_codigo in restricciones:
                            restriccion_emp = restricciones[empleado_codigo]
                            jornadas_prohibidas = restriccion_emp.get('jornadas_prohibidas', [])
                            if jornadas_prohibidas:
                                jornadas_prohibidas_normalizadas = [normalizar_jornada(j) for j in jornadas_prohibidas]
                                jornada_en_posicion = secuencia_mapeada[pos % len(secuencia_mapeada)]
                                jornada_en_posicion_normalizada = normalizar_jornada(jornada_en_posicion)
                                if jornada_en_posicion_normalizada in jornadas_prohibidas_normalizadas:
                                    puede_asignar_posicion = False
                        
                        if puede_asignar_posicion:
                            if empleado_codigo in dict_resultados.keys():
                                continue
                            else:
                                log_print(f'--- (buscar_coincidencias_historico) Coincidencia encontrada para la ventana {ventana} del empleado {empleado_codigo}', 'dias_regulares')
                                # La posición es en la secuencia de jornadas
                                dict_resultados[empleado_codigo] = pos
                                copy_df_historico_mapeado = copy_df_historico_mapeado.drop(row_data.name)
                            break
                    else:
                        continue

            value_len_ventana -= 1
            copy_df_historico_mapeado = copy_df_historico_mapeado.iloc[:, 1:]

    # Fase 1: Asignar posiciones disponibles a empleados no asignados
    # (excluyendo los que ya fueron asignados por restricciones de acoplamiento Y los empleados con bajas)
    empleados_asignados = set(dict_resultados.keys())
    empleados_asignados.update(empleados_con_bajas_set)  # EXCLUIR empleados con bajas (VAC, INC, LIC)
    empleados_no_asignados = [emp for emp in list_empleados if emp not in empleados_asignados]
    # Usar len_secuencia_jornadas (ajustada) en lugar de len(secuencia_mapeada) para incluir todas las posiciones
    posiciones_disponibles = [pos for pos in range(len_secuencia_jornadas) if pos not in dict_resultados.values()]
    
    log_print(f"--- (buscar_coincidencias_historico) Empleados con bajas excluidos de asignación: {sorted(empleados_con_bajas_set)}", 'dias_regulares')
    
    log_print(f"--- (buscar_coincidencias_historico) Empleados ya asignados (incluyendo restricciones): {len(empleados_asignados)}", 'dias_regulares')
    log_print(f"--- (buscar_coincidencias_historico) Empleados pendientes de asignar: {len(empleados_no_asignados)}", 'dias_regulares')
    log_print(f"--- (buscar_coincidencias_historico) Posiciones disponibles: {len(posiciones_disponibles)}", 'dias_regulares')
    
    log_print(f"--- (buscar_coincidencias_historico) Empleados sin asignar: {len(empleados_no_asignados)}, Posiciones disponibles: {len(posiciones_disponibles)}", 'dias_regulares')
    
    # Primero, llenar todas las posiciones disponibles con empleados no asignados
    if empleados_no_asignados and posiciones_disponibles:
        random.shuffle(posiciones_disponibles)
        random.shuffle(empleados_no_asignados)
        
        # Asignar un empleado a cada posición disponible (considerando restricciones)
        asignaciones_restantes = min(len(empleados_no_asignados), len(posiciones_disponibles))
        posiciones_asignadas = []
        for i in range(asignaciones_restantes):
            empleado_codigo = int(empleados_no_asignados[i])
            
            # Buscar una posición que no esté prohibida para este empleado
            posicion_encontrada = None
            for pos in posiciones_disponibles:
                if pos in posiciones_asignadas:
                    continue
                
                puede_asignar = True
                if restricciones and empleado_codigo in restricciones:
                    restriccion_emp = restricciones[empleado_codigo]
                    jornadas_prohibidas = restriccion_emp.get('jornadas_prohibidas', [])
                    if jornadas_prohibidas:
                        jornadas_prohibidas_normalizadas = [normalizar_jornada(j) for j in jornadas_prohibidas]
                        jornada_en_posicion = secuencia_mapeada[pos % len(secuencia_mapeada)]
                        jornada_en_posicion_normalizada = normalizar_jornada(jornada_en_posicion)
                        if jornada_en_posicion_normalizada in jornadas_prohibidas_normalizadas:
                            puede_asignar = False
                
                if puede_asignar:
                    posicion_encontrada = pos
                    break
            
            if posicion_encontrada is not None:
                dict_resultados[empleado_codigo] = posicion_encontrada
                posiciones_asignadas.append(posicion_encontrada)
                log_print(f"--- (buscar_coincidencias_historico) Empleado {empleado_codigo} asignado a posición {posicion_encontrada}", 'dias_regulares')
            else:
                # Si no se encontró posición válida, asignar la primera disponible (fallback)
                for pos in posiciones_disponibles:
                    if pos not in posiciones_asignadas:
                        dict_resultados[empleado_codigo] = pos
                        posiciones_asignadas.append(pos)
                        log_print(f"--- (buscar_coincidencias_historico) Empleado {empleado_codigo} asignado a posición {pos} (sin restricciones válidas)", 'dias_regulares')
                        break
        
        # Actualizar listas
        empleados_no_asignados = empleados_no_asignados[asignaciones_restantes:]
        posiciones_disponibles = posiciones_disponibles[asignaciones_restantes:]
    
    # Fase 2: Si aún quedan empleados sin asignar, distribuirlos equitativamente entre todas las posiciones
    # IMPORTANTE: empleados_no_asignados ya excluye a los empleados con bajas (se calculó arriba con empleados_asignados.update(empleados_con_bajas_set))
    if empleados_no_asignados:
        log_print(f"--- (buscar_coincidencias_historico) Distribuyendo {len(empleados_no_asignados)} empleados restantes entre todas las posiciones...", 'dias_regulares')
        log_print(f"--- (buscar_coincidencias_historico) Empleados a distribuir (ya excluyen bajas): {empleados_no_asignados}", 'dias_regulares')
        todas_las_posiciones = list(range(len_secuencia_jornadas))
        random.shuffle(todas_las_posiciones)
        
        # Distribuir empleados equitativamente entre todas las posiciones (considerando restricciones)
        for i, empleado in enumerate(empleados_no_asignados):
            # Verificar una vez más que no sea un empleado con baja (doble verificación)
            empleado_codigo = int(empleado)
            if empleado_codigo in empleados_con_bajas_set:
                log_print(f"--- (buscar_coincidencias_historico) ⚠️ ADVERTENCIA: Intentando asignar empleado con baja {empleado_codigo}, saltando...", 'dias_regulares')
                continue
            
            # Buscar posición que no esté prohibida
            posicion_encontrada = None
            for j in range(len(todas_las_posiciones)):
                pos = todas_las_posiciones[(i + j) % len(todas_las_posiciones)]
                
                puede_asignar = True
                if restricciones and empleado_codigo in restricciones:
                    restriccion_emp = restricciones[empleado_codigo]
                    jornadas_prohibidas = restriccion_emp.get('jornadas_prohibidas', [])
                    if jornadas_prohibidas:
                        jornadas_prohibidas_normalizadas = [normalizar_jornada(j) for j in jornadas_prohibidas]
                        jornada_en_posicion = secuencia_mapeada[pos % len(secuencia_mapeada)]
                        jornada_en_posicion_normalizada = normalizar_jornada(jornada_en_posicion)
                        if jornada_en_posicion_normalizada in jornadas_prohibidas_normalizadas:
                            puede_asignar = False
                
                if puede_asignar:
                    posicion_encontrada = pos
                    break
            
            if posicion_encontrada is not None:
                dict_resultados[empleado_codigo] = posicion_encontrada
                log_print(f"--- (buscar_coincidencias_historico) Empleado {empleado_codigo} asignado a posición {posicion_encontrada} (distribución equitativa)", 'dias_regulares')
            else:
                # Fallback: asignar primera posición disponible
                pos = todas_las_posiciones[i % len(todas_las_posiciones)]
                dict_resultados[empleado_codigo] = pos
                log_print(f"--- (buscar_coincidencias_historico) Empleado {empleado_codigo} asignado a posición {pos} (fallback)", 'dias_regulares')
    
    # Fase 3: Si quedan posiciones vacías, redistribuir empleados para ocuparlas
    posiciones_ocupadas = set(dict_resultados.values())
    posiciones_vacias = [pos for pos in range(len_secuencia_jornadas) if pos not in posiciones_ocupadas]
    
    if posiciones_vacias:
        log_print(f"--- (buscar_coincidencias_historico) Redistribuyendo empleados para ocupar {len(posiciones_vacias)} posiciones vacías...", 'dias_regulares')
        # Obtener empleados que están en posiciones duplicadas
        posiciones_empleados = {}
        for emp, pos in dict_resultados.items():
            if pos not in posiciones_empleados:
                posiciones_empleados[pos] = []
            posiciones_empleados[pos].append(emp)
        
        # Encontrar posiciones con múltiples empleados
        empleados_para_redistribuir = []
        for pos, empleados_en_pos in posiciones_empleados.items():
            if len(empleados_en_pos) > 1:
                # Dejar uno en la posición y mover los demás
                empleados_para_redistribuir.extend(empleados_en_pos[1:])
        
        # Asignar empleados redistribuidos a posiciones vacías
        random.shuffle(empleados_para_redistribuir)
        random.shuffle(posiciones_vacias)
        
        for i, empleado in enumerate(empleados_para_redistribuir):
            if i < len(posiciones_vacias):
                nueva_pos = posiciones_vacias[i]
                dict_resultados[empleado] = nueva_pos
                log_print(f"--- (buscar_coincidencias_historico) Empleado {empleado} redistribuido a posición {nueva_pos}", 'dias_regulares')
    
    # Verificación final
    empleados_finales_asignados = set(dict_resultados.keys())
    posiciones_finales_ocupadas = set(dict_resultados.values())
    
    log_print("--- (buscar_coincidencias_historico) Resumen final ---", 'dias_regulares')
    log_print(f"--- (buscar_coincidencias_historico) Total empleados: {len(list_empleados)}", 'dias_regulares')
    log_print(f"--- (buscar_coincidencias_historico) Empleados con bajas (excluidos): {len(empleados_con_bajas_set)}", 'dias_regulares')
    log_print(f"--- (buscar_coincidencias_historico) Empleados disponibles para asignación: {empleados_disponibles}", 'dias_regulares')
    log_print(f"--- (buscar_coincidencias_historico) Empleados asignados: {len(empleados_finales_asignados)}", 'dias_regulares')
    log_print(f"--- (buscar_coincidencias_historico) Posiciones en secuencia: {len(secuencia_mapeada)}", 'dias_regulares')
    log_print(f"--- (buscar_coincidencias_historico) Posiciones ocupadas: {len(posiciones_finales_ocupadas)}", 'dias_regulares')
    
    # Verificar que NO haya empleados con bajas en dict_resultados
    empleados_con_bajas_en_resultados = empleados_finales_asignados.intersection(empleados_con_bajas_set)
    if empleados_con_bajas_en_resultados:
        log_print(f"--- (buscar_coincidencias_historico) ❌ ERROR CRÍTICO: Empleados con bajas fueron asignados: {sorted(empleados_con_bajas_en_resultados)}", 'dias_regulares')
        # Remover empleados con bajas de dict_resultados
        for emp_baja in empleados_con_bajas_en_resultados:
            del dict_resultados[emp_baja]
            log_print(f"--- (buscar_coincidencias_historico) ✅ Empleado {emp_baja} removido de dict_resultados", 'dias_regulares')
        # Recalcular después de remover
        empleados_finales_asignados = set(dict_resultados.keys())
    
    # Verificar que todos los empleados DISPONIBLES estén asignados (no el total, sino los disponibles)
    if len(empleados_finales_asignados) != empleados_disponibles:
        log_print(f"--- (buscar_coincidencias_historico) ⚠️ ERROR: Faltan {empleados_disponibles - len(empleados_finales_asignados)} empleados disponibles por asignar", 'dias_regulares')
    elif len(posiciones_finales_ocupadas) != len(secuencia_mapeada):
        log_print(f"--- (buscar_coincidencias_historico) ⚠️ ERROR: Faltan {len(secuencia_mapeada) - len(posiciones_finales_ocupadas)} posiciones por ocupar", 'dias_regulares')
    else:
        log_print("--- (buscar_coincidencias_historico) ✅ Todos los empleados asignados y todas las posiciones ocupadas", 'dias_regulares')


def seleccionador_equitativo(
    list_empleados: list,
    list_secuencia_extendida: list,
    df_historico: pd.DataFrame,
    dict_restricciones: dict = None,
    dict_jornadas_iniciales_forzadas: dict = None
) -> dict:
    """
    Selecciona de manera equitativa la posición inicial en la secuencia de jornadas para cada empleado
    basándose en el histórico de jornadas trabajadas.

    Esta función analiza el histórico de jornadas de cada empleado y determina la posición óptima
    en la secuencia de rotación para garantizar una distribución equitativa de las jornadas,
    evitando que los empleados repitan patrones de jornadas consecutivas.

    Args:
        list_empleados (list): Lista de códigos de empleados a asignar turnos.
        list_secuencia_extendida (list): Secuencia de jornadas extendida (ya extendida según cantidad de empleados).
        df_historico (pd.DataFrame): DataFrame con el histórico de jornadas trabajadas por empleado.
                                   Debe contener columnas: 'Empleado', 'NombreEmpleado', 'Cargo'
                                   y columnas adicionales con las jornadas históricas (ya mapeadas).
        dict_restricciones (dict, optional): Diccionario con restricciones por empleado.
            Estructura: {
                empleado_id: {
                    'turnos_prohibidos': ['Turno1', 'Turno2'],  # opcional
                    'jornadas_prohibidas': ['noche']  # opcional
                }
            }
        dict_jornadas_iniciales_forzadas (dict, optional): Diccionario que especifica jornadas forzadas para empleados.
            Estructura: {empleado_id: "jornada_deseada"} (ej: {123: "noche", 456: "tarde"}).
            Estos empleados iniciarán en posiciones que les asignen la jornada especificada en la primera semana.
            Tiene alta prioridad sobre el cálculo equitativo normal.

    Returns:
        dict: Diccionario donde las claves son los códigos de empleados y los valores son
              las posiciones iniciales (índices) en la secuencia de jornadas para cada empleado.
    """
    log_print("\n" + "="*80, 'dias_regulares')
    log_print("=== (seleccionador_equitativo) Inicio de la función seleccionador_equitativo ===", 'dias_regulares')
    log_print("="*80 + "\n", 'dias_regulares')
    log_print(f"--- (seleccionador_equitativo) Secuencia extendida recibida: {list_secuencia_extendida}", 'dias_regulares')
    log_print(f"--- (seleccionador_equitativo) Longitud secuencia extendida: {len(list_secuencia_extendida)}", 'dias_regulares')

    # Convertir todos los códigos de empleado a enteros regulares de Python
    list_empleados = [int(emp) for emp in list_empleados]
    
    if len(list_empleados) == 1:
        return {list_empleados[0]: 0}

    # Normalizar secuencia de jornadas extendida
    list_secuencia = [normalizar_jornada(j) for j in list_secuencia_extendida]

    
    # Procesar jornadas iniciales forzadas (alta prioridad)
    dict_resultados = {}
    list_posiciones_disponibles = list(range(len(list_secuencia)))
    list_empleados_disponibles = list_empleados.copy()
    
    if dict_jornadas_iniciales_forzadas:
        log_print(f"--- (seleccionador_equitativo) Procesando jornadas iniciales forzadas: {dict_jornadas_iniciales_forzadas}", 'dias_regulares')
        
        for value_posicion, jornada in enumerate(list_secuencia): 
            if jornada in dict_jornadas_iniciales_forzadas.values():
                if value_posicion in list_posiciones_disponibles:
                    # Iterar para encontrar la clave (empleado) que forzó esta jornada
                    for empleado_clave, jornada_valor in dict_jornadas_iniciales_forzadas.items():
                        if jornada_valor == jornada and empleado_clave not in dict_resultados:
                            # Convertir empleado_clave a entero si es necesario
                            empleado_clave_int = int(empleado_clave)
                            # ASIGNACIÓN CORREGIDA: Usar la clave (empleado_clave) como índice
                            dict_resultados[empleado_clave_int] = value_posicion 
                            # Quitar la posición y el empleado de las listas disponibles
                            list_posiciones_disponibles.remove(value_posicion)
                            if empleado_clave_int in list_empleados_disponibles:
                                list_empleados_disponibles.remove(empleado_clave_int)
                            log_print(f"--- (seleccionador_equitativo) Empleado {empleado_clave_int} asignado a posición {value_posicion - 1} (jornada forzada)", 'dias_regulares')
                            break  # Salir del bucle interno cuando se asigna
                                            
    N = len(list_secuencia)
    K = 0
    list_secuencia_duplicada = list_secuencia * 2  # Secuencia duplicada para buscar coincidencias

    log_print('--- (seleccionador_equitativo) ------------------------------------------------', 'dias_regulares')

    # Validar que df_historico no esté vacío antes de procesar
    if df_historico is not None and not df_historico.empty and 'Empleado' in df_historico.columns:
        # Obtener columnas de semanas (todas excepto las fijas)
        columnas_fijas = ['Empleado', 'NombreEmpleado', 'Cargo']
        columnas_semanas = [col for col in df_historico.columns if col not in columnas_fijas]
        columnas_semanas_ordenadas = sorted(columnas_semanas, key=lambda x: pd.to_datetime(x) if isinstance(x, str) else x)
        
        log_print(f"--- (seleccionador_equitativo) Histórico disponible con {len(columnas_semanas_ordenadas)} semanas", 'dias_regulares')
        
        while K < N and list_empleados_disponibles:
            for pos in range(N):
                if pos in list_posiciones_disponibles and list_empleados_disponibles:
                    ventana = list_secuencia_duplicada[K+pos:N+pos]
                    len_ventana = len(ventana)
                    
                    log_print(f"--- (seleccionador_equitativo) Posición {pos}, K={K}, ventana tamaño {len_ventana}: {ventana}", 'dias_regulares')
                    
                    # Solo procesar si hay suficientes semanas en el histórico
                    if len_ventana <= len(columnas_semanas_ordenadas):
                        # Obtener las últimas N semanas del histórico
                        columnas_ventana_historico = columnas_semanas_ordenadas[-len_ventana:]
                        
                        for empleado in list_empleados_disponibles.copy():  # Usar copy para evitar modificar durante iteración
                            try:
                                # Buscar el empleado en el histórico
                                historico_fila = df_historico[df_historico['Empleado'] == empleado]
                                
                                if not historico_fila.empty:
                                    # Obtener los valores de las últimas N semanas
                                    historico_ventana = historico_fila[columnas_ventana_historico].iloc[0].tolist()
                                    
                                    # Normalizar valores del histórico
                                    historico_ventana_normalizada = [
                                        normalizar_jornada(str(val)) if pd.notna(val) and str(val).strip() and str(val) != 'nan'
                                        else ''
                                        for val in historico_ventana
                                    ]
                                    
                                    # Normalizar ventana de la secuencia
                                    ventana_normalizada = [normalizar_jornada(j) for j in ventana]
                                    
                                    log_print(f"--- (seleccionador_equitativo) Empleado {empleado} - histórico: {historico_ventana_normalizada}", 'dias_regulares')
                                    
                                    # Comparar ventanas (coincidencia exacta)
                                    if historico_ventana_normalizada == ventana_normalizada:
                                        log_print(f"--- (seleccionador_equitativo) ✅ Coincidencia exacta para empleado {empleado} en posición {pos}", 'dias_regulares')
                                        dict_resultados[empleado] = pos
                                        list_empleados_disponibles.remove(empleado)
                                        list_posiciones_disponibles.remove(pos)
                                        break  # Salir del bucle de empleados cuando se encuentra coincidencia
                            except (KeyError, IndexError, ValueError) as e:
                                log_print(f"--- (seleccionador_equitativo) ⚠️ Error procesando empleado {empleado}: {e}", 'dias_regulares')
                                continue
            K += 1
    else:
        log_print("--- (seleccionador_equitativo) ⚠️ No hay histórico disponible o está vacío", 'dias_regulares')

    # Asignación aleatoria para empleados restantes
    if list_empleados_disponibles and list_posiciones_disponibles:
        log_print(f'--- (seleccionador_equitativo) Asignación ALEATORIA para {len(list_empleados_disponibles)} empleados restantes', 'dias_regulares')
        random.shuffle(list_posiciones_disponibles)
        for empleado, pos in zip(list_empleados_disponibles, list_posiciones_disponibles):
            log_print(f"--- (seleccionador_equitativo) Asignando aleatoriamente: empleado {empleado} -> pos {pos}", 'dias_regulares')
            dict_resultados[empleado] = pos

    log_print(f"--- (seleccionador_equitativo) ✅ Total empleados asignados: {len(dict_resultados)}", 'dias_regulares')
    log_print(f"--- (seleccionador_equitativo) Resultado: {dict_resultados}", 'dias_regulares')
    
    return dict_resultados


def mapear_jornada_a_turnos(jornada: str, turnos: list, turnos_info: dict = None) -> list:
    """
    Mapea una jornada a la lista de turnos disponibles que pertenecen a esa jornada.
    
    Args:
        jornada: Jornada normalizada (manana, tarde, noche, etc.)
        turnos: Lista de diccionarios con 'turno', 'cantidad', 'jornada'
        turnos_info: Diccionario opcional con mapeo {turno: jornada} desde Excel
    
    Returns:
        list: Lista de turnos que pertenecen a la jornada especificada
    """
    jornada_normalizada = normalizar_jornada(jornada)
    turnos_disponibles = []
    
    for turno_data in turnos:
        turno = turno_data.get('turno', '')
        if not turno:
            continue
        
        # Obtener jornada del turno
        jornada_turno = turno_data.get('jornada', '')
        if not jornada_turno and turnos_info:
            jornada_turno = turnos_info.get(turno, '')
        
        if jornada_turno:
            jornada_turno_normalizada = normalizar_jornada(jornada_turno)
            if jornada_turno_normalizada == jornada_normalizada:
                turnos_disponibles.append(turno)
        else:
            # Si no hay jornada, normalizar el turno y comparar
            turno_normalizado = normalizar_jornada(turno)
            if turno_normalizado == jornada_normalizada:
                turnos_disponibles.append(turno)
    
    return turnos_disponibles


def validar_dias_especiales_parametrizados(
    fecha_inicio: str,
    fecha_fin: str,
    turnos_finesemana: dict,
    dias_festivos: list
) -> tuple[bool, str]:
    """
    Valida que todos los sábados, domingos y festivos del período tengan turnos configurados.
    
    Args:
        fecha_inicio: Fecha de inicio en formato 'YYYY-MM-DD'
        fecha_fin: Fecha de fin en formato 'YYYY-MM-DD'
        turnos_finesemana: Diccionario con estructura {sabado: [{turno, cantidad}], domingo: [...], festivo: [...]}
        dias_festivos: Lista de fechas festivas en formato 'YYYY-MM-DD'
    
    Returns:
        tuple: (es_valido, mensaje_error)
    """
    
    # Convertir fechas a datetime
    fecha_inicio_dt = datetime.strptime(fecha_inicio, '%Y-%m-%d')
    fecha_fin_dt = datetime.strptime(fecha_fin, '%Y-%m-%d')
    
    # Verificar estructura de turnos_finesemana
    if not turnos_finesemana:
        return False, "No se ha configurado turnos_finesemana"
    
    # Obtener listas de turnos por tipo
    turnos_sabado = turnos_finesemana.get('sabado', [])
    turnos_domingo = turnos_finesemana.get('domingo', [])
    turnos_festivo = turnos_finesemana.get('festivo', [])
    
    # Primero identificar qué tipos de días especiales existen en el período
    fecha_actual_check = fecha_inicio_dt
    hay_sabados = False
    hay_domingos = False
    hay_festivos = False
    
    while fecha_actual_check <= fecha_fin_dt:
        fecha_str_check = fecha_actual_check.strftime('%Y-%m-%d')
        dia_semana_check = fecha_actual_check.weekday()
        
        if dias_festivos and fecha_str_check in dias_festivos:
            hay_festivos = True
        if dia_semana_check == 5:
            hay_sabados = True
        if dia_semana_check == 6:
            hay_domingos = True
        
        # Si ya encontramos todos los tipos, podemos salir antes
        if hay_sabados and hay_domingos and hay_festivos:
            break
        
        fecha_actual_check += timedelta(days=1)
    
    # Solo verificar configuración para los tipos que realmente existen
    if hay_sabados and not turnos_sabado:
        return False, "Hay sábados en el período pero no se han configurado turnos para sábados"
    if hay_domingos and not turnos_domingo:
        return False, "Hay domingos en el período pero no se han configurado turnos para domingos"
    if hay_festivos and not turnos_festivo:
        return False, "Hay festivos en el período pero no se han configurado turnos para festivos"
    
    # Recorrer el período y verificar cada día especial
    fecha_actual = fecha_inicio_dt
    dias_faltantes = []
    dias_especiales_encontrados = []
    
    while fecha_actual <= fecha_fin_dt:
        fecha_str = fecha_actual.strftime('%Y-%m-%d')
        dia_semana = fecha_actual.weekday()  # 0=Lunes, 5=Sábado, 6=Domingo
        
        es_festivo = dias_festivos and fecha_str in dias_festivos
        es_sabado = dia_semana == 5
        es_domingo = dia_semana == 6
        
        if es_festivo:
            dias_especiales_encontrados.append(f"{fecha_str} (Festivo)")
            # Verificar si hay estructura por fecha (más específica)
            turnos_por_fecha = turnos_finesemana.get('por_fecha', {})
            turnos_festivo_por_fecha = turnos_por_fecha.get('festivo', {})
            
            if fecha_str in turnos_festivo_por_fecha:
                # Verificar turnos específicos para esta fecha
                turnos_fecha_especifica = turnos_festivo_por_fecha[fecha_str]
                total_cantidad = sum(t.get('cantidad', 0) for t in turnos_fecha_especifica)
                if total_cantidad == 0:
                    dias_faltantes.append(f"{fecha_str} (Festivo - sin turnos con cantidad > 0)")
            else:
                # Fallback: verificar lista general de festivos
                if not turnos_festivo:
                    dias_faltantes.append(f"{fecha_str} (Festivo - sin configuración)")
                else:
                    total_cantidad = sum(t.get('cantidad', 0) for t in turnos_festivo)
                    if total_cantidad == 0:
                        dias_faltantes.append(f"{fecha_str} (Festivo - sin turnos con cantidad > 0)")
        elif es_sabado:
            dias_especiales_encontrados.append(f"{fecha_str} (Sábado)")
            # Verificar si hay estructura por fecha (más específica)
            turnos_por_fecha = turnos_finesemana.get('por_fecha', {})
            turnos_sabado_por_fecha = turnos_por_fecha.get('sabado', {})
            
            if fecha_str in turnos_sabado_por_fecha:
                # Verificar turnos específicos para esta fecha
                turnos_fecha_especifica = turnos_sabado_por_fecha[fecha_str]
                total_cantidad = sum(t.get('cantidad', 0) for t in turnos_fecha_especifica)
                print(f"--- (validar_dias_especiales_parametrizados) {fecha_str} (Sábado): total_cantidad={total_cantidad}, turnos={turnos_fecha_especifica}")
                if total_cantidad == 0:
                    dias_faltantes.append(f"{fecha_str} (Sábado - sin turnos con cantidad > 0)")
            else:
                # Si no hay configuración específica para esta fecha, es un error
                dias_faltantes.append(f"{fecha_str} (Sábado - sin configuración para esta fecha)")
        elif es_domingo:
            dias_especiales_encontrados.append(f"{fecha_str} (Domingo)")
            # Verificar si hay estructura por fecha (más específica)
            turnos_por_fecha = turnos_finesemana.get('por_fecha', {})
            turnos_domingo_por_fecha = turnos_por_fecha.get('domingo', {})
            
            if fecha_str in turnos_domingo_por_fecha:
                # Verificar turnos específicos para esta fecha
                turnos_fecha_especifica = turnos_domingo_por_fecha[fecha_str]
                total_cantidad = sum(t.get('cantidad', 0) for t in turnos_fecha_especifica)
                print(f"--- (validar_dias_especiales_parametrizados) {fecha_str} (Domingo): total_cantidad={total_cantidad}, turnos={turnos_fecha_especifica}")
                if total_cantidad == 0:
                    dias_faltantes.append(f"{fecha_str} (Domingo - sin turnos con cantidad > 0)")
            else:
                # Si no hay configuración específica para esta fecha, es un error
                dias_faltantes.append(f"{fecha_str} (Domingo - sin configuración para esta fecha)")
        
        fecha_actual += timedelta(days=1)
    
    print(f"--- (validar_dias_especiales_parametrizados) Días especiales encontrados en el período: {len(dias_especiales_encontrados)}")
    print(f"--- (validar_dias_especiales_parametrizados) Días especiales: {dias_especiales_encontrados}")
    print(f"--- (validar_dias_especiales_parametrizados) Días faltantes: {len(dias_faltantes)}")
    
    if dias_faltantes:
        mensaje = f"Días especiales sin parametrizar: {', '.join(dias_faltantes[:10])}"
        if len(dias_faltantes) > 10:
            mensaje += f" y {len(dias_faltantes) - 10} más"
        print(f"--- (validar_dias_especiales_parametrizados) ❌ Validación fallida: {mensaje}")
        return False, mensaje
    
    print("--- (validar_dias_especiales_parametrizados) ✅ Todos los días especiales están parametrizados")
    return True, ""


def es_dia_especial(fecha_str: str, dias_festivos: list = None) -> bool:
    """
    Determina si una fecha es día especial (sábado, domingo o festivo).
    
    Args:
        fecha_str: Fecha en formato 'YYYY-MM-DD'
        dias_festivos: Lista de fechas festivas en formato 'YYYY-MM-DD' (opcional)
    
    Returns:
        bool: True si es especial, False si es regular
    """
    try:
        fecha_dt = datetime.strptime(fecha_str, '%Y-%m-%d')
        dia_semana = fecha_dt.weekday()  # 0=Lunes, 5=Sábado, 6=Domingo
        
        # Verificar si es sábado o domingo
        es_sabado = dia_semana == 5
        es_domingo = dia_semana == 6
        
        # Verificar si es festivo
        es_festivo = dias_festivos and fecha_str in dias_festivos
        
        return es_sabado or es_domingo or es_festivo
    except ValueError:
        return False


def obtener_ultimo_dia_historico(
    empleado: int,
    cargo: str,
    fecha_inicio: str,
    dias_festivos: list = None,
    asignaciones_periodo_anterior: list = None
) -> dict:
    """
    Obtiene el último día con asignación histórica del empleado antes de fecha_inicio.
    
    Prioridad:
    1. Asignaciones del período anterior (si existen)
    2. Asignaciones históricas de la base de datos
    
    Args:
        empleado: ID del empleado
        cargo: Cargo/especialidad
        fecha_inicio: Fecha de inicio del nuevo período en formato 'YYYY-MM-DD'
        dias_festivos: Lista de fechas festivas en formato 'YYYY-MM-DD' (opcional)
        asignaciones_periodo_anterior: Lista de asignaciones del período anterior (opcional)
    
    Returns:
        dict: {'fecha': fecha_str, 'turno': turno, 'es_especial': bool} o None si no hay histórico
    """
    fecha_inicio_dt = datetime.strptime(fecha_inicio, '%Y-%m-%d')
    fecha_limite = fecha_inicio_dt - timedelta(days=1)
    
    # Primero verificar asignaciones del período anterior (tienen prioridad)
    if asignaciones_periodo_anterior:
        asignaciones_empleado_periodo_anterior = [
            a for a in asignaciones_periodo_anterior
            if a.get('empleado_id') == empleado or str(a.get('empleado_id')) == str(empleado)
        ]
        
        if asignaciones_empleado_periodo_anterior:
            # Encontrar la fecha más reciente antes de fecha_inicio
            fechas_validas = []
            for a in asignaciones_empleado_periodo_anterior:
                fecha_str = a.get('fecha')
                if fecha_str:
                    try:
                        fecha_dt = pd.to_datetime(fecha_str)
                        if isinstance(fecha_dt, pd.Timestamp):
                            fecha_dt = fecha_dt.to_pydatetime()
                        if fecha_dt < fecha_inicio_dt:
                            fechas_validas.append({
                                'fecha': fecha_str,
                                'fecha_dt': fecha_dt,
                                'turno': a.get('turno', '')
                            })
                    except (ValueError, TypeError):
                        continue
            
            if fechas_validas:
                # Ordenar por fecha descendente y tomar la más reciente
                fechas_validas.sort(key=lambda x: x['fecha_dt'], reverse=True)
                ultima = fechas_validas[0]
                es_especial = es_dia_especial(ultima['fecha'], dias_festivos)
                return {
                    'fecha': ultima['fecha'],
                    'turno': ultima['turno'],
                    'es_especial': es_especial
                }
    
    # Si no hay período anterior, consultar base de datos
    try:
        asignaciones_historicas = AsignacionTurnoHistorica.objects.filter(
            cargo=cargo,
            empleado_id=empleado,
            fecha__lt=fecha_inicio_dt.date()
        ).order_by('-fecha')[:1]
        
        if asignaciones_historicas.exists():
            asignacion = asignaciones_historicas[0]
            fecha_str = asignacion.fecha.strftime('%Y-%m-%d')
            es_especial = es_dia_especial(fecha_str, dias_festivos)
            return {
                'fecha': fecha_str,
                'turno': asignacion.turno,
                'es_especial': es_especial
            }
    except Exception as e:
        print(f"--- (obtener_ultimo_dia_historico) Error consultando BD para empleado {empleado}: {e}")
    
    return None


def obtener_tipo_primer_dia(fecha_inicio: str, dias_festivos: list = None) -> dict:
    """
    Determina si el primer día de la nueva asignación es regular o especial.
    
    Args:
        fecha_inicio: Fecha de inicio en formato 'YYYY-MM-DD'
        dias_festivos: Lista de fechas festivas en formato 'YYYY-MM-DD' (opcional)
    
    Returns:
        dict: {'fecha': fecha_str, 'es_especial': bool}
    """
    es_especial = es_dia_especial(fecha_inicio, dias_festivos)
    return {
        'fecha': fecha_inicio,
        'es_especial': es_especial
    }


def determinar_escenario_acoplamiento(
    fecha_inicio: str,
    cargo: str,
    dias_festivos: list = None,
    asignaciones_periodo_anterior: list = None
) -> dict:
    """
    Determina el escenario de acoplamiento solo con las fechas, sin necesidad de consultar empleados.
    
    Args:
        fecha_inicio: Fecha de inicio del nuevo período en formato 'YYYY-MM-DD'
        cargo: Cargo/especialidad para consultar la base de datos si no hay período anterior
        dias_festivos: Lista de fechas festivas en formato 'YYYY-MM-DD' (opcional)
        asignaciones_periodo_anterior: Lista de asignaciones del período anterior (opcional)
    
    Returns:
        dict: {
            'escenario': int (1-4) o None si no hay histórico,
            'ultimo_dia_historico': {'fecha': str, 'es_especial': bool} o None,
            'primer_dia_nueva': {'fecha': str, 'es_especial': bool}
        }
    """
    # Obtener tipo del primer día
    primer_dia_nueva = obtener_tipo_primer_dia(fecha_inicio, dias_festivos)
    primer_es_especial = primer_dia_nueva['es_especial']
    
    # Determinar último día histórico (fecha máxima del período anterior)
    ultimo_dia_historico = None
    fecha_inicio_dt = datetime.strptime(fecha_inicio, '%Y-%m-%d')
    
    if asignaciones_periodo_anterior:
        # Encontrar la fecha máxima antes de fecha_inicio
        fechas_validas = []
        for a in asignaciones_periodo_anterior:
            fecha_str = a.get('fecha')
            if fecha_str:
                try:
                    fecha_dt = pd.to_datetime(fecha_str)
                    if isinstance(fecha_dt, pd.Timestamp):
                        fecha_dt = fecha_dt.to_pydatetime()
                    if fecha_dt < fecha_inicio_dt:
                        fechas_validas.append(fecha_dt)
                except (ValueError, TypeError):
                    continue
        
        if fechas_validas:
            # Obtener la fecha más reciente
            fecha_max = max(fechas_validas)
            fecha_max_str = fecha_max.strftime('%Y-%m-%d')
            es_especial = es_dia_especial(fecha_max_str, dias_festivos)
            ultimo_dia_historico = {
                'fecha': fecha_max_str,
                'es_especial': es_especial
            }
    
    # Si no hay período anterior, consultar base de datos para encontrar el último día histórico
    if not ultimo_dia_historico:
        try:
            from .models import AsignacionTurnoHistorica
            asignaciones_historicas = AsignacionTurnoHistorica.objects.filter(
                cargo=cargo,
                fecha__lt=fecha_inicio_dt.date()
            ).order_by('-fecha')[:1]
            
            if asignaciones_historicas.exists():
                asignacion = asignaciones_historicas[0]
                fecha_str = asignacion.fecha.strftime('%Y-%m-%d')
                es_especial = es_dia_especial(fecha_str, dias_festivos)
                ultimo_dia_historico = {
                    'fecha': fecha_str,
                    'es_especial': es_especial
                }
        except Exception as e:
            print(f"--- (determinar_escenario_acoplamiento) Error consultando BD: {e}")
    
    # Si no hay histórico, no hay escenario
    if not ultimo_dia_historico:
        return {
            'escenario': None,
            'ultimo_dia_historico': None,
            'primer_dia_nueva': primer_dia_nueva
        }
    
    ultimo_es_especial = ultimo_dia_historico['es_especial']
    
    # Determinar escenario
    if ultimo_es_especial and not primer_es_especial:
        escenario = 1
    elif not ultimo_es_especial and not primer_es_especial:
        escenario = 2
    elif not ultimo_es_especial and primer_es_especial:
        escenario = 3
    else:  # ultimo_es_especial and primer_es_especial
        escenario = 4
    
    return {
        'escenario': escenario,
        'ultimo_dia_historico': ultimo_dia_historico,
        'primer_dia_nueva': primer_dia_nueva
    }


def obtener_asignaciones_historicas_previas(
    list_empleados: list,
    cargo: str,
    fecha_inicio: str,
    asignaciones_periodo_anterior: list = None
) -> dict:
    """
    Obtiene todas las asignaciones históricas antes de fecha_inicio y construye el diccionario asignaciones_previas.
    
    Prioridad:
    1. Asignaciones del período anterior (si existen)
    2. Asignaciones históricas de la base de datos
    
    Args:
        list_empleados: Lista de códigos de empleados
        cargo: Cargo/especialidad
        fecha_inicio: Fecha de inicio en formato 'YYYY-MM-DD'
        asignaciones_periodo_anterior: Lista de asignaciones del período anterior (opcional)
    
    Returns:
        dict: {empleado_id: {fecha_str: turno}} con asignaciones previas
    """
    fecha_inicio_dt = datetime.strptime(fecha_inicio, '%Y-%m-%d')
    list_empleados_int = [int(emp) for emp in list_empleados]
    
    asignaciones_previas = {emp: {} for emp in list_empleados_int}
    
    # Primero agregar asignaciones del período anterior (tienen prioridad)
    if asignaciones_periodo_anterior:
        for a in asignaciones_periodo_anterior:
            empleado_id = a.get('empleado_id')
            if empleado_id:
                try:
                    empleado_id_int = int(empleado_id)
                    if empleado_id_int in asignaciones_previas:
                        fecha_str = a.get('fecha')
                        turno = a.get('turno', '')
                        if fecha_str:
                            # Convertir fecha a string si es necesario
                            if isinstance(fecha_str, pd.Timestamp):
                                fecha_str = fecha_str.strftime('%Y-%m-%d')
                            elif not isinstance(fecha_str, str):
                                fecha_str = str(fecha_str)
                            
                            # Solo agregar si es antes de fecha_inicio
                            try:
                                fecha_dt = datetime.strptime(fecha_str, '%Y-%m-%d')
                                if fecha_dt < fecha_inicio_dt:
                                    asignaciones_previas[empleado_id_int][fecha_str] = turno
                            except ValueError:
                                continue
                except (ValueError, TypeError):
                    continue
    
    # Luego agregar asignaciones históricas de BD (solo si no existen ya en período anterior)
    try:
        asignaciones_historicas = AsignacionTurnoHistorica.objects.filter(
            cargo=cargo,
            empleado_id__in=list_empleados_int,
            fecha__lt=fecha_inicio_dt.date()
        ).values('empleado_id', 'fecha', 'turno')
        
        for a in asignaciones_historicas:
            empleado_id = int(a['empleado_id'])
            if empleado_id in asignaciones_previas:
                fecha_str = a['fecha'].strftime('%Y-%m-%d')
                turno = a['turno']
                
                # Solo agregar si no existe ya (período anterior tiene prioridad)
                if fecha_str not in asignaciones_previas[empleado_id]:
                    asignaciones_previas[empleado_id][fecha_str] = turno
    except Exception as e:
        print(f"--- (obtener_asignaciones_historicas_previas) Error consultando BD: {e}")
    
    return asignaciones_previas


def obtener_secuencia_historica_empleado(
    empleado: int,
    cargo: str,
    fecha_inicio: str,
    dias_festivos: list = None,
    asignaciones_periodo_anterior: list = None,
    horarios_turnos: dict = None,
    turnos_info: dict = None,
    cantidad_dias: int = 7
) -> list:
    """
    Obtiene la secuencia histórica de jornadas del empleado (últimos días regulares trabajados antes de fecha_inicio).
    Obtiene desde el último día histórico hacia atrás, hasta completar cantidad_dias días regulares.
    
    Args:
        empleado: ID del empleado
        cargo: Cargo/especialidad
        fecha_inicio: Fecha de inicio del nuevo período en formato 'YYYY-MM-DD'
        dias_festivos: Lista de fechas festivas en formato 'YYYY-MM-DD' (opcional)
        asignaciones_periodo_anterior: Lista de asignaciones del período anterior (opcional)
        horarios_turnos: Diccionario con horarios {turno: {'inicio': time, 'fin': time, 'jornada': str}}
        turnos_info: Diccionario opcional con mapeo {turno: jornada} desde Excel
        cantidad_dias: Cantidad de días regulares históricos a obtener (default: 7 para una semana)
    
    Returns:
        list: Lista de jornadas históricas en orden cronológico (más antiguo a más reciente)
              Ejemplo: ['manana', 'tarde', 'noche', 'manana', 'tarde', 'noche', 'manana']
    """
    fecha_inicio_dt = datetime.strptime(fecha_inicio, '%Y-%m-%d')
    fecha_limite = fecha_inicio_dt - timedelta(days=1)
    
    secuencia_historica = []
    asignaciones_ordenadas = []
    
    # Obtener todas las asignaciones históricas (sin límite de fecha inicial, solo hasta fecha_limite)
    # Primero verificar asignaciones del período anterior (tienen prioridad)
    if asignaciones_periodo_anterior:
        asignaciones_empleado_periodo_anterior = [
            a for a in asignaciones_periodo_anterior
            if (a.get('empleado_id') == empleado or str(a.get('empleado_id')) == str(empleado))
            and a.get('fecha')
        ]
        
        for a in asignaciones_empleado_periodo_anterior:
            fecha_str = a.get('fecha')
            turno = a.get('turno', '')
            
            if fecha_str and turno and turno != 'DES':
                try:
                    fecha_dt = pd.to_datetime(fecha_str)
                    if isinstance(fecha_dt, pd.Timestamp):
                        fecha_dt = fecha_dt.to_pydatetime()
                    
                    # Solo incluir si es antes de fecha_inicio y es día regular
                    if fecha_dt < fecha_inicio_dt:
                        es_especial = es_dia_especial(fecha_str, dias_festivos)
                        if not es_especial:  # Solo días regulares
                            # Obtener jornada del turno
                            jornada = None
                            if turno in horarios_turnos:
                                jornada_raw = horarios_turnos[turno].get('jornada', '')
                                jornada = normalizar_jornada(jornada_raw)
                            elif turnos_info and turno in turnos_info:
                                jornada_raw = turnos_info[turno]
                                jornada = normalizar_jornada(jornada_raw)
                            
                            if jornada:
                                asignaciones_ordenadas.append({
                                    'fecha': fecha_str,
                                    'fecha_dt': fecha_dt,
                                    'turno': turno,
                                    'jornada': jornada
                                })
                except (ValueError, TypeError):
                    continue
    
    # Luego agregar asignaciones históricas de BD (solo si no existen ya en período anterior)
    try:
        asignaciones_historicas = AsignacionTurnoHistorica.objects.filter(
            cargo=cargo,
            empleado_id=empleado,
            fecha__lt=fecha_inicio_dt.date()
        ).order_by('-fecha')  # Ordenar descendente (más reciente primero)
        
        for asignacion in asignaciones_historicas:
            fecha_str = asignacion.fecha.strftime('%Y-%m-%d')
            turno = asignacion.turno
            
            # Solo incluir si es día regular y no existe ya en período anterior
            es_especial = es_dia_especial(fecha_str, dias_festivos)
            if not es_especial and turno != 'DES':
                # Verificar si ya existe en asignaciones_ordenadas
                existe = any(a['fecha'] == fecha_str for a in asignaciones_ordenadas)
                if not existe:
                    # Obtener jornada del turno
                    jornada = None
                    if turno in horarios_turnos:
                        jornada_raw = horarios_turnos[turno].get('jornada', '')
                        jornada = normalizar_jornada(jornada_raw)
                    elif turnos_info and turno in turnos_info:
                        jornada_raw = turnos_info[turno]
                        jornada = normalizar_jornada(jornada_raw)
                    
                    if jornada:
                        fecha_dt = datetime.combine(asignacion.fecha, datetime.min.time())
                        asignaciones_ordenadas.append({
                            'fecha': fecha_str,
                            'fecha_dt': fecha_dt,
                            'turno': turno,
                            'jornada': jornada
                        })
    except Exception as e:
        print(f"--- (obtener_secuencia_historica_empleado) Error consultando BD para empleado {empleado}: {e}")
    
    # Ordenar por fecha descendente (más reciente primero) y tomar los últimos cantidad_dias días regulares
    asignaciones_ordenadas.sort(key=lambda x: x['fecha_dt'], reverse=True)
    
    # Tomar solo los últimos cantidad_dias días regulares (los más cercanos a fecha_inicio)
    asignaciones_ordenadas = asignaciones_ordenadas[:cantidad_dias]
    
    # Ordenar por fecha ascendente (más antiguo a más reciente) para la secuencia
    asignaciones_ordenadas.sort(key=lambda x: x['fecha_dt'])
    
    # Extraer solo las jornadas
    secuencia_historica = [a['jornada'] for a in asignaciones_ordenadas]
    
    print(f"--- (obtener_secuencia_historica_empleado) Empleado {empleado}: Secuencia histórica obtenida ({len(secuencia_historica)} días): {secuencia_historica}")
    if asignaciones_ordenadas:
        print(f"--- (obtener_secuencia_historica_empleado) Fechas: {[a['fecha'] for a in asignaciones_ordenadas]}")
    
    return secuencia_historica


def aplicar_acoplamiento(
    list_empleados: list,
    secuencia_jornadas: list,
    secuencia_madre_jornadas: list,
    df_historico: pd.DataFrame,
    escenario: int,
    fecha_inicio: str,
    cargo: str,
    dias_festivos: list,
    asignaciones_periodo_anterior: list = None,
    horarios_turnos: dict = None,
    turnos_info: dict = None,
    turnos: list = None
) -> dict:
    """
    Aplica la lógica de acoplamiento según el escenario detectado.
    Retorna posiciones iniciales, restricciones, asignaciones directas y empleados excluidos.
    
    Args:
        list_empleados: Lista de códigos de empleados
        secuencia_jornadas: Secuencia de jornadas que define el patrón de rotación
        secuencia_madre_jornadas: Secuencia madre de jornadas (sin duplicación por multiplicador)
        df_historico: DataFrame con el histórico de jornadas trabajadas por empleado
        escenario: Número de escenario (1-4) o None
        fecha_inicio: Fecha de inicio del nuevo período en formato 'YYYY-MM-DD'
        cargo: Cargo/especialidad
        dias_festivos: Lista de fechas festivas en formato 'YYYY-MM-DD'
        asignaciones_periodo_anterior: Lista de asignaciones del período anterior (opcional)
        horarios_turnos: Diccionario con horarios {turno: {'inicio': time, 'fin': time, 'jornada': str}}
        turnos_info: Diccionario opcional con mapeo {turno: jornada} desde Excel
        turnos: Lista de diccionarios con 'turno', 'cantidad', 'jornada'
    
    Returns:
        dict: {
            'posiciones_iniciales': {empleado_id: posicion},
            'restricciones': {empleado_id: {'turnos_prohibidos': [...], 'jornadas_prohibidas': [...]}},
            'asignaciones_directas': {empleado_id: {'fecha': 'turno'}},
            'empleados_excluidos': set()
        }
    """
    print("\n" + "="*80)
    print("=== (aplicar_acoplamiento) Inicio de la función aplicar_acoplamiento ===")
    print("="*80 + "\n")
    
    # Inicializar estructuras de retorno
    posiciones_iniciales = {}
    restricciones = {}
    asignaciones_directas = {}
    empleados_excluidos = set()
    
    # Convertir empleados a enteros
    list_empleados_int = [int(emp) for emp in list_empleados]
    
    # Normalizar secuencias
    secuencia_mapeada = [normalizar_jornada(j) for j in secuencia_jornadas]
    secuencia_madre_mapeada = [normalizar_jornada(j) for j in secuencia_madre_jornadas]
    
    # Obtener asignaciones históricas previas
    asignaciones_previas = obtener_asignaciones_historicas_previas(
        list_empleados=list_empleados_int,
        cargo=cargo,
        fecha_inicio=fecha_inicio,
        asignaciones_periodo_anterior=asignaciones_periodo_anterior
    )
    
    # Obtener tipo del primer día
    primer_dia_nueva = obtener_tipo_primer_dia(fecha_inicio, dias_festivos)
    
    if not escenario:
        print("--- (aplicar_acoplamiento) Sin escenario detectado, no hay acoplamiento")
        return {
            'posiciones_iniciales': {},
            'restricciones': {},
            'asignaciones_directas': {},
            'empleados_excluidos': set()
        }
    
    escenarios_texto = {
        1: "Escenario 1: Histórico Especial → Nueva Regular",
        2: "Escenario 2: Histórico Regular → Nueva Regular",
        3: "Escenario 3: Histórico Regular → Nueva Especial",
        4: "Escenario 4: Histórico Especial → Nueva Especial"
    }
    print(f"--- (aplicar_acoplamiento) ESCENARIO: {escenarios_texto[escenario]}")
    
    # ESCENARIO 1: Histórico Especial → Nueva Regular
    if escenario == 1:
        print("--- (aplicar_acoplamiento) Procesando Escenario 1...")
        
        # Calcular longitud de secuencia extendida
        len_secuencia_jornadas_temp = len(secuencia_mapeada)
        len_secuencia_madre_temp = len(secuencia_madre_mapeada)
        empleados_disponibles_temp = len(list_empleados_int)
        while empleados_disponibles_temp > len_secuencia_jornadas_temp:
            len_secuencia_jornadas_temp += len_secuencia_madre_temp
        
        # Encontrar posiciones de jornada noche en secuencia extendida
        posiciones_noche_base = [i for i, jornada in enumerate(secuencia_mapeada) if normalizar_jornada(jornada) == 'noche']
        posiciones_noche = []
        for offset in range(0, len_secuencia_jornadas_temp, len(secuencia_mapeada)):
            for pos_base in posiciones_noche_base:
                posicion_completa = offset + pos_base
                if posicion_completa < len_secuencia_jornadas_temp:
                    posiciones_noche.append(posicion_completa)
        
        # Identificar empleados con restricción de jornada noche
        empleados_con_restriccion_noche = []
        for empleado in list_empleados_int:
            ultimo_dia_historico = obtener_ultimo_dia_historico(
                empleado=empleado,
                cargo=cargo,
                fecha_inicio=fecha_inicio,
                dias_festivos=dias_festivos,
                asignaciones_periodo_anterior=asignaciones_periodo_anterior
            )
            
            if ultimo_dia_historico and ultimo_dia_historico.get('es_especial'):
                turno_historico = ultimo_dia_historico.get('turno', '')
                jornada_historico = None
                if turno_historico and turno_historico != 'DES':
                    if turno_historico in horarios_turnos:
                        jornada_raw = horarios_turnos[turno_historico].get('jornada', '')
                        jornada_historico = normalizar_jornada(jornada_raw)
                    elif turnos_info and turno_historico in turnos_info:
                        jornada_raw = turnos_info[turno_historico]
                        jornada_historico = normalizar_jornada(jornada_raw)
                
                if jornada_historico == 'noche':
                    empleados_con_restriccion_noche.append(empleado)
                else:
                    # Otra jornada: aplicar restricción de 12h (se maneja en asignador_turnos)
                    restricciones[empleado] = {
                        'turnos_prohibidos': [],
                        'jornadas_prohibidas': [],
                        'razon': 'Escenario 1: Aplicar restricción 12h'
                    }
        
        # Asignar posiciones de noche a empleados que la requieren
        if posiciones_noche and empleados_con_restriccion_noche:
            # Calcular posiciones anteriores a las de noche
            posiciones_anteriores_noche = []
            for pos_noche in posiciones_noche:
                pos_anterior = (pos_noche - 1) % len_secuencia_jornadas_temp
                if pos_anterior < 0:
                    pos_anterior = len_secuencia_jornadas_temp - 1
                posiciones_anteriores_noche.append(pos_anterior)
            
            # Distribuir equitativamente
            posiciones_anteriores_disponibles = posiciones_anteriores_noche.copy()
            random.shuffle(posiciones_anteriores_disponibles)
            random.shuffle(empleados_con_restriccion_noche)
            
            for i, empleado in enumerate(empleados_con_restriccion_noche):
                if i < len(posiciones_anteriores_disponibles):
                    posicion_asignada = posiciones_anteriores_disponibles[i]
                    posiciones_iniciales[empleado] = posicion_asignada
                    print(f"--- (aplicar_acoplamiento) Empleado {empleado} → Posición {posicion_asignada} (noche)")
                else:
                    posicion_asignada = posiciones_anteriores_noche[0]
                    posiciones_iniciales[empleado] = posicion_asignada
                    print(f"--- (aplicar_acoplamiento) Empleado {empleado} → Posición {posicion_asignada} (noche)")
    
    # ESCENARIO 2: Histórico Regular → Nueva Regular
    elif escenario == 2:
        print("--- (aplicar_acoplamiento) Procesando Escenario 2...")
        
        fecha_inicio_dt = datetime.strptime(fecha_inicio, '%Y-%m-%d')
        
        # Identificar días regulares de la primera semana (bloque 0)
        lunes_semana = fecha_inicio_dt - timedelta(days=fecha_inicio_dt.weekday())
        domingo_semana = lunes_semana + timedelta(days=6)
        
        dias_primera_semana = []
        fecha_actual = lunes_semana
        while fecha_actual <= domingo_semana:
            fecha_str = fecha_actual.strftime('%Y-%m-%d')
            if not es_dia_especial(fecha_str, dias_festivos):
                dias_primera_semana.append(fecha_str)
            fecha_actual += timedelta(days=1)
        
        dias_primera_semana.sort()
        print(f"--- (aplicar_acoplamiento) Días regulares primera semana: {dias_primera_semana}")
        
        # Identificar días ya asignados del período anterior
        dias_ya_asignados = {}
        if asignaciones_periodo_anterior:
            for a in asignaciones_periodo_anterior:
                fecha_str = a.get('fecha')
                turno = a.get('turno', '')
                empleado_id = a.get('empleado_id')
                
                if fecha_str and turno and turno != 'DES' and empleado_id:
                    try:
                        fecha_dt = datetime.strptime(fecha_str, '%Y-%m-%d')
                        if lunes_semana <= fecha_dt <= domingo_semana:
                            if not es_dia_especial(fecha_str, dias_festivos):
                                if fecha_str not in dias_ya_asignados:
                                    dias_ya_asignados[fecha_str] = []
                                dias_ya_asignados[fecha_str].append({
                                    'empleado_id': empleado_id,
                                    'turno': turno
                                })
                    except (ValueError, TypeError):
                        continue
        
        # Si no hay días ya asignados, consultar BD histórica
        if not dias_ya_asignados:
            try:
                asignaciones_historicas_bd = AsignacionTurnoHistorica.objects.filter(
                    cargo=cargo,
                    fecha__gte=lunes_semana.date(),
                    fecha__lte=domingo_semana.date(),
                    fecha__lt=fecha_inicio_dt.date()
                ).order_by('fecha')
                
                for asignacion in asignaciones_historicas_bd:
                    fecha_str = asignacion.fecha.strftime('%Y-%m-%d')
                    turno = asignacion.turno
                    
                    if not es_dia_especial(fecha_str, dias_festivos) and turno != 'DES':
                        if fecha_str not in dias_ya_asignados:
                            dias_ya_asignados[fecha_str] = []
                        dias_ya_asignados[fecha_str].append({
                            'empleado_id': asignacion.empleado_id,
                            'turno': turno
                        })
            except Exception as e:
                print(f"--- (aplicar_acoplamiento) Error consultando BD histórica: {e}")
        
        dias_ya_asignados_lista = sorted(dias_ya_asignados.keys())
        print(f"--- (aplicar_acoplamiento) Días regulares ya asignados: {dias_ya_asignados_lista}")
        
        # Calcular turno promedio por empleado
        from collections import Counter
        turno_promedio_por_empleado = {}
        
        for empleado in list_empleados_int:
            turnos_empleado_dias_asignados = []
            for dia, asignaciones in dias_ya_asignados.items():
                for asignacion in asignaciones:
                    emp_id = asignacion.get('empleado_id')
                    if (emp_id == empleado or str(emp_id) == str(empleado)):
                        turnos_empleado_dias_asignados.append(asignacion.get('turno'))
            
            if turnos_empleado_dias_asignados:
                contador_turnos = Counter(turnos_empleado_dias_asignados)
                turno_mas_comun = contador_turnos.most_common(1)[0][0]
                turno_promedio_por_empleado[empleado] = turno_mas_comun
        
        # Construir asignaciones directas para la primera semana
        dias_restantes = [dia for dia in dias_primera_semana if dia not in dias_ya_asignados_lista]
        
        for empleado in list_empleados_int:
            asignaciones_directas[empleado] = {}
            
            # Mantener días ya asignados
            for dia in dias_ya_asignados_lista:
                for asignacion in dias_ya_asignados[dia]:
                    emp_id = asignacion.get('empleado_id')
                    if (emp_id == empleado or str(emp_id) == str(empleado)):
                        asignaciones_directas[empleado][dia] = asignacion.get('turno')
                        break
            
            # Asignar turno promedio a días restantes
            if empleado in turno_promedio_por_empleado:
                turno_promedio = turno_promedio_por_empleado[empleado]
                for dia in dias_restantes:
                    asignaciones_directas[empleado][dia] = turno_promedio
            else:
                # Si no tiene turno promedio pero tiene asignaciones en días ya asignados, mantenerlas
                for dia in dias_ya_asignados_lista:
                    if dia not in asignaciones_directas[empleado]:
                        for asignacion in dias_ya_asignados[dia]:
                            emp_id = asignacion.get('empleado_id')
                            if (emp_id == empleado or str(emp_id) == str(empleado)):
                                asignaciones_directas[empleado][dia] = asignacion.get('turno')
                                break
        
        print(f"--- (aplicar_acoplamiento) Asignaciones directas creadas para {len(asignaciones_directas)} empleados")
        print(f"--- (aplicar_acoplamiento) Los empleados usarán seleccionador_equitativo desde la segunda semana")
    
    # ESCENARIO 3: Histórico Regular → Nueva Especial
    elif escenario == 3:
        print("--- (aplicar_acoplamiento) Procesando Escenario 3...")
        
        # Aplicar restricción de 12h (se maneja en asignador_turnos)
        for empleado in list_empleados_int:
            restricciones[empleado] = {
                'turnos_prohibidos': [],
                'jornadas_prohibidas': [],
                'razon': 'Escenario 3: Aplicar restricción 12h'
            }
    
    # ESCENARIO 4: Histórico Especial → Nueva Especial
    elif escenario == 4:
        print("--- (aplicar_acoplamiento) Procesando Escenario 4...")
        
        # Aplicar restricciones de fin de semana (se maneja en asignador_turnos)
        for empleado in list_empleados_int:
            restricciones[empleado] = {
                'turnos_prohibidos': [],
                'jornadas_prohibidas': [],
                'razon': 'Escenario 4: Aplicar restricciones de fin de semana'
            }
    
    print(f"--- (aplicar_acoplamiento) Posiciones iniciales: {len(posiciones_iniciales)}")
    print(f"--- (aplicar_acoplamiento) Restricciones: {len(restricciones)}")
    print(f"--- (aplicar_acoplamiento) Asignaciones directas: {len(asignaciones_directas)}")
    print("="*80 + "\n")
    
    return {
        'posiciones_iniciales': posiciones_iniciales,
        'restricciones': restricciones,
        'asignaciones_directas': asignaciones_directas,
        'empleados_excluidos': empleados_excluidos
    }


def aplicar_restricciones_acoplamiento(
    empleado: int,
    ultimo_dia_historico: dict,
    primer_dia_nueva: dict,
    horarios_turnos: dict,
    asignaciones_previas: dict,
    turnos: list,
    turnos_info: dict = None
) -> dict:
    """
    Aplica las reglas de acoplamiento según los 4 escenarios posibles.
    
    Escenarios:
    1. Histórico especial → Nueva regular: Si jornada noche, mantener noche toda la semana. Si otra jornada, ≥12h después.
    2. Histórico regular → Nueva regular: Turno que empiece ≥12h después del fin del turno anterior (aplicar a toda la semana).
    3. Histórico regular → Nueva especial: Turno que empiece ≥12h después del fin del turno anterior.
    4. Histórico especial → Nueva especial: Aplicar restricciones de grupos de fin de semana.
    
    Args:
        empleado: ID del empleado
        ultimo_dia_historico: {'fecha': fecha_str, 'turno': turno, 'es_especial': bool} o None
        primer_dia_nueva: {'fecha': fecha_str, 'es_especial': bool}
        horarios_turnos: Diccionario con horarios {turno: {'inicio': time, 'fin': time, 'jornada': str}}
        asignaciones_previas: Diccionario {empleado_id: {fecha_str: turno}} con asignaciones previas
        turnos: Lista de diccionarios con 'turno', 'cantidad', 'jornada'
        turnos_info: Diccionario opcional con mapeo {turno: jornada} desde Excel
    
    Returns:
        dict: {'puede_asignar': bool, 'turnos_permitidos': list, 'jornada_forzada': str o None, 'razon': str}
    """
    # Si no hay último día histórico, no hay restricciones
    if not ultimo_dia_historico:
        return {
            'puede_asignar': True,
            'turnos_permitidos': None,  # Todos los turnos permitidos
            'jornada_forzada': None,
            'razon': 'No hay asignación histórica previa'
        }
    
    ultimo_es_especial = ultimo_dia_historico['es_especial']
    primer_es_especial = primer_dia_nueva['es_especial']
    turno_historico = ultimo_dia_historico.get('turno', '')
    
    # Obtener jornada del turno histórico
    jornada_historico = None
    if turno_historico and turno_historico != 'DES':
        # Intentar obtener jornada de horarios_turnos primero
        if turno_historico in horarios_turnos:
            jornada_raw = horarios_turnos[turno_historico].get('jornada', '')
            jornada_historico = normalizar_jornada(jornada_raw)
        # Si no está en horarios_turnos, intentar con turnos_info
        elif turnos_info and turno_historico in turnos_info:
            jornada_raw = turnos_info[turno_historico]
            jornada_historico = normalizar_jornada(jornada_raw)
    
    # ESCENARIO 1: Histórico especial → Nueva regular
    if ultimo_es_especial and not primer_es_especial:
        if jornada_historico == 'noche':
            # Mantener jornada nocturna toda la semana nueva
            turnos_noche = mapear_jornada_a_turnos('noche', turnos, turnos_info)
            return {
                'puede_asignar': True,
                'turnos_permitidos': turnos_noche,
                'jornada_forzada': 'noche',
                'razon': 'Escenario 1: Histórico especial (noche) → Nueva regular. Mantener noche toda la semana.'
            }
        else:
            # Otra jornada: turno que empiece ≥12h después del fin del turno anterior
            # Esta restricción se aplicará al primer día, pero para toda la semana
            return {
                'puede_asignar': True,
                'turnos_permitidos': None,  # Se validará con restricción de 12h
                'jornada_forzada': None,
                'razon': 'Escenario 1: Histórico especial (otra jornada) → Nueva regular. Aplicar restricción 12h.'
            }
    
    # ESCENARIO 2: Histórico regular → Nueva regular
    elif not ultimo_es_especial and not primer_es_especial:
        # Completar la semana como venía (secuencia histórica) y la siguiente semana se calcula normalmente
        return {
            'puede_asignar': True,
            'turnos_permitidos': None,  # Se validará con restricción de 12h solo el primer día
            'jornada_forzada': None,
            'usar_secuencia_historica': True,  # Indicador para usar secuencia histórica en bloque 0
            'razon': 'Escenario 2: Histórico regular → Nueva regular. Completar semana con secuencia histórica, siguiente semana normal.'
        }
    
    # ESCENARIO 3: Histórico regular → Nueva especial
    elif not ultimo_es_especial and primer_es_especial:
        # Turno que empiece ≥12h después del fin del turno anterior
        return {
            'puede_asignar': True,
            'turnos_permitidos': None,  # Se validará con restricción de 12h
            'jornada_forzada': None,
            'razon': 'Escenario 3: Histórico regular → Nueva especial. Aplicar restricción 12h.'
        }
    
    # ESCENARIO 4: Histórico especial → Nueva especial
    elif ultimo_es_especial and primer_es_especial:
        # Aplicar restricciones de grupos de fin de semana (ya implementadas en el código)
        return {
            'puede_asignar': True,
            'turnos_permitidos': None,  # Se validará con restricciones de fin de semana existentes
            'jornada_forzada': None,
            'razon': 'Escenario 4: Histórico especial → Nueva especial. Aplicar restricciones de fin de semana.'
        }
    
    # Caso por defecto (no debería llegar aquí)
    return {
        'puede_asignar': True,
        'turnos_permitidos': None,
        'jornada_forzada': None,
        'razon': 'Sin restricciones específicas de acoplamiento'
    }


def asignador_turnos(
    list_empleados: list,
    fecha_inicio: str,
    fecha_fin: str,
    turnos: list,
    dict_selec_equitativo_secuencia: dict,
    secuencia_tecnico: list,
    cargo: str,
    grupo: str = None,
    turnos_finesemana: dict = None,
    dias_festivos: list = None,
    horarios_turnos: dict = None,
    asignaciones_periodo_anterior: list = None,
    empleados_con_bajas: dict = None,
    escenario: int = None,
    asignaciones_directas_acoplamiento: dict = None
) -> pd.DataFrame:
    """
    Asigna turnos a empleados considerando secuencia de rotación de técnicos y días especiales.
    
    Args:
        list_empleados: Lista de códigos de empleados
        fecha_inicio: Fecha de inicio en formato 'YYYY-MM-DD'
        fecha_fin: Fecha de fin en formato 'YYYY-MM-DD'
        turnos: Lista de diccionarios con 'turno', 'cantidad', 'jornada'
        dict_selec_equitativo_secuencia: Diccionario {empleado: posición_inicial} de seleccionador_equitativo
        secuencia_tecnico: Lista de jornadas ordenadas (secuencia de rotación)
        cargo: Cargo/especialidad (para logging)
        grupo: Grupo (opcional, para cargar turnos_info)
        turnos_finesemana: Diccionario con estructura {sabado: [{turno, cantidad}], domingo: [...], festivo: [...]}
        dias_festivos: Lista de fechas festivas en formato 'YYYY-MM-DD'
        horarios_turnos: Diccionario con horarios de turnos
        asignaciones_periodo_anterior: Lista de asignaciones del período anterior (opcional)
    
    Returns:
        pd.DataFrame: DataFrame con columnas ['Día', 'Turno', 'Empleado']
    """
    log_print("\n" + "="*80, 'general')
    log_print("=== (asignador_turnos) Inicio de la asignación de turnos ===", 'general')
    log_print("="*80 + "\n", 'general')
    log_print(f"--- (asignador_turnos) Cargo: {cargo}", 'general')
    log_print(f"--- (asignador_turnos) Fecha inicio: {fecha_inicio}", 'general')
    log_print(f"--- (asignador_turnos) Fecha fin: {fecha_fin}", 'general')
    log_print(f"--- (asignador_turnos) Cantidad de empleados: {len(list_empleados)}", 'general')
    log_print(f"--- (asignador_turnos) Secuencia técnico: {secuencia_tecnico}", 'general')
    
    # Convertir fechas a datetime (necesario para validación)
    fecha_inicio_dt = datetime.strptime(fecha_inicio, '%Y-%m-%d')
    fecha_fin_dt = datetime.strptime(fecha_fin, '%Y-%m-%d')
    
    # Validar días especiales - Extraer directamente de los datos del frontend
    print("\n=== (asignador_turnos) Verificando días especiales en el período ===")
    
    # Extraer días especiales directamente de turnos_finesemana y dias_festivos
    dias_especiales_detectados = []
    list_dias_especiales = []
    
    if turnos_finesemana:
        # Extraer estructura de turnos por fecha
        if 'por_fecha' in turnos_finesemana and isinstance(turnos_finesemana['por_fecha'], dict):
            turnos_sabado_por_fecha = turnos_finesemana['por_fecha'].get('sabado', {})
            turnos_domingo_por_fecha = turnos_finesemana['por_fecha'].get('domingo', {})
            turnos_festivo_por_fecha = turnos_finesemana['por_fecha'].get('festivo', {})
        else:
            # Estructura alternativa
            turnos_sabado_por_fecha = turnos_finesemana.get('sabado', {}) if isinstance(turnos_finesemana.get('sabado'), dict) else {}
            turnos_domingo_por_fecha = turnos_finesemana.get('domingo', {}) if isinstance(turnos_finesemana.get('domingo'), dict) else {}
            turnos_festivo_por_fecha = turnos_finesemana.get('festivo', {}) if isinstance(turnos_finesemana.get('festivo'), dict) else {}
        
        # Agregar sábados (solo los que están en el período)
        for fecha_str in turnos_sabado_por_fecha.keys():
            try:
                fecha_dt = datetime.strptime(fecha_str, '%Y-%m-%d').date()
                if fecha_inicio_dt.date() <= fecha_dt <= fecha_fin_dt.date():
                    list_dias_especiales.append(fecha_str)
                    dias_especiales_detectados.append(f"{fecha_str} (Sábado)")
            except ValueError:
                continue
        
        # Agregar domingos (solo los que están en el período)
        for fecha_str in turnos_domingo_por_fecha.keys():
            try:
                fecha_dt = datetime.strptime(fecha_str, '%Y-%m-%d').date()
                if fecha_inicio_dt.date() <= fecha_dt <= fecha_fin_dt.date():
                    if fecha_str not in list_dias_especiales:  # Evitar duplicados
                        list_dias_especiales.append(fecha_str)
                        dias_especiales_detectados.append(f"{fecha_str} (Domingo)")
            except ValueError:
                continue
        
        # Agregar festivos desde turnos_festivo_por_fecha (solo los que están en el período)
        for fecha_str in turnos_festivo_por_fecha.keys():
            try:
                fecha_dt = datetime.strptime(fecha_str, '%Y-%m-%d').date()
                if fecha_inicio_dt.date() <= fecha_dt <= fecha_fin_dt.date():
                    if fecha_str not in list_dias_especiales:  # Evitar duplicados
                        list_dias_especiales.append(fecha_str)
                        dias_especiales_detectados.append(f"{fecha_str} (Festivo)")
            except ValueError:
                continue
    
    # Agregar festivos adicionales desde dias_festivos que no estén ya en list_dias_especiales
    if dias_festivos:
        for fecha_str in dias_festivos:
            try:
                fecha_dt = datetime.strptime(fecha_str, '%Y-%m-%d').date()
                if fecha_inicio_dt.date() <= fecha_dt <= fecha_fin_dt.date():
                    if fecha_str not in list_dias_especiales:  # Evitar duplicados
                        list_dias_especiales.append(fecha_str)
                        dias_especiales_detectados.append(f"{fecha_str} (Festivo)")
            except ValueError:
                continue
    
    hay_dias_especiales = len(list_dias_especiales) > 0
    
    print(f"--- (asignador_turnos) Días especiales detectados: {len(dias_especiales_detectados)}")
    if dias_especiales_detectados:
        print(f"--- (asignador_turnos) Días especiales: {dias_especiales_detectados[:10]}{'...' if len(dias_especiales_detectados) > 10 else ''}")
    
    # Si hay días especiales en el período, DEBE haber configuración
    if hay_dias_especiales:
        print(f"--- (asignador_turnos) ✅ Se detectaron días especiales, validando configuración...")
        if not turnos_finesemana:
            raise ValueError("No se puede generar la malla: Hay días especiales (sábados, domingos o festivos) en el período pero no se ha proporcionado la configuración de turnos_finesemana")
        if dias_festivos is None:
            raise ValueError("No se puede generar la malla: Hay días especiales en el período pero no se ha proporcionado la lista de dias_festivos")
        
        print("--- (asignador_turnos) Validando días especiales con turnos_finesemana ---")
        es_valido, mensaje_error = validar_dias_especiales_parametrizados(
            fecha_inicio, fecha_fin, turnos_finesemana, dias_festivos or []
        )
        if not es_valido:
            print(f"--- (asignador_turnos) ❌ Error de validación: {mensaje_error}")
            raise ValueError(f"No se puede generar la malla: {mensaje_error}")
        print("--- (asignador_turnos) ✅ Validación de días especiales exitosa")
    else:
        print("--- (asignador_turnos) ℹ️ No se detectaron días especiales en el período, no se requiere validación")
    
    # ========================================================================
    # DETECTAR SI EL PERÍODO TERMINA EN DÍA ESPECIAL
    # Si termina en día especial, necesitamos calcular los días regulares
    # de la semana siguiente para validar correctamente los días especiales finales
    # ========================================================================
    fecha_fin_es_especial = es_dia_especial(fecha_fin, dias_festivos)
    fecha_fin_extendida = fecha_fin_dt  # Por defecto, usar fecha_fin original
    
    if fecha_fin_es_especial:
        print(f"--- (asignador_turnos) ⚠️ El período termina en día especial: {fecha_fin}")
        # Calcular el domingo de la semana SIGUIENTE (para incluir días regulares de la próxima semana)
        # Si fecha_fin es domingo, necesitamos el domingo de la semana siguiente (7 días después)
        # Si fecha_fin es sábado, necesitamos el domingo de la semana siguiente (8 días después)
        # Si fecha_fin es otro día especial, necesitamos el domingo de la semana que contiene fecha_fin + 7 días
        dia_semana_fin = fecha_fin_dt.weekday()
        if dia_semana_fin == 6:  # Si es domingo
            # Extender hasta el domingo de la semana siguiente (7 días después)
            fecha_fin_extendida = fecha_fin_dt + timedelta(days=7)
        else:
            # Calcular el domingo de la semana que contiene fecha_fin, luego sumar 7 días para la semana siguiente
            dias_hasta_domingo_actual = 6 - dia_semana_fin
            domingo_semana_actual = fecha_fin_dt + timedelta(days=dias_hasta_domingo_actual)
            fecha_fin_extendida = domingo_semana_actual + timedelta(days=7)  # Domingo de la semana siguiente
        print(f"--- (asignador_turnos) Extendiendo cálculo hasta: {fecha_fin_extendida.strftime('%Y-%m-%d')} (solo para cálculo de días especiales)")
    else:
        print(f"--- (asignador_turnos) El período termina en día regular: {fecha_fin}")
    
    # Generar lista de días regulares (todos los días del período menos los especiales)
    # Si el período termina en día especial, incluir también días regulares de la semana siguiente
    list_dias = []
    fecha_actual = fecha_inicio_dt
    fecha_limite_calculo = fecha_fin_extendida if fecha_fin_es_especial else fecha_fin_dt
    
    while fecha_actual <= fecha_limite_calculo:
        fecha_str = fecha_actual.strftime('%Y-%m-%d')
        # Solo agregar días regulares (no especiales)
        if fecha_str not in list_dias_especiales:
            # Si estamos dentro del período original, agregar siempre
            if fecha_actual <= fecha_fin_dt:
                list_dias.append(fecha_str)
            elif fecha_fin_es_especial and fecha_actual > fecha_fin_dt:
                # Si estamos fuera del período original, solo agregar si es día regular (no especial)
                if not es_dia_especial(fecha_str, dias_festivos):
                    list_dias.append(fecha_str)
        fecha_actual += timedelta(days=1)
    
    if fecha_fin_es_especial:
        dias_fuera_periodo = [d for d in list_dias if datetime.strptime(d, '%Y-%m-%d') > fecha_fin_dt]
        dias_dentro_periodo = [d for d in list_dias if datetime.strptime(d, '%Y-%m-%d') <= fecha_fin_dt]
        print(f"--- (asignador_turnos) Días regulares dentro del período: {len(dias_dentro_periodo)}")
        print(f"--- (asignador_turnos) Días regulares fuera del período (solo para cálculo): {len(dias_fuera_periodo)}")
        if dias_fuera_periodo:
            print(f"--- (asignador_turnos) Días regulares fuera del período: {dias_fuera_periodo[:5]}{'...' if len(dias_fuera_periodo) > 5 else ''}")
    
    print(f"--- (asignador_turnos) Días regulares a asignar: {len(list_dias)}")
    print(f"--- (asignador_turnos) Días especiales a asignar: {len(list_dias_especiales)}")
    
    # Convertir días a datetime para calcular bloques semanales
    dias_dt = [datetime.strptime(d, '%Y-%m-%d') for d in list_dias]
    
    # Calcular número de semana para cada día (0-indexed)
    bloques = []
    
    # Encontrar el lunes más cercano anterior a la fecha de inicio
    fecha_inicio_dt_calc = dias_dt[0]
    lunes_inicio = fecha_inicio_dt_calc - timedelta(days=fecha_inicio_dt_calc.weekday())
    
    for dia in dias_dt:
        # Calcular semanas desde el lunes de inicio del período (1 semana = 7 días)
        semanas_desde_inicio = (dia - lunes_inicio).days // 7
        bloques.append(semanas_desde_inicio)
    
    # Crear diccionario de días por semana
    dias_por_bloque = {}
    for i, bloque in enumerate(bloques):
        if bloque not in dias_por_bloque:
            dias_por_bloque[bloque] = []
        dias_por_bloque[bloque].append(list_dias[i])
    
    print(f"--- (asignador_turnos) Bloques semanales: {len(set(bloques))}")
    
    # Crear DataFrame de turnos
    df_turnos = pd.DataFrame([
        {
            'Turno': turno_data.get('turno', ''),
            'Cantidad': turno_data.get('cantidad', 0)
        }
        for turno_data in turnos
        if turno_data.get('turno') and turno_data.get('cantidad', 0) > 0
    ])
    
    if df_turnos.empty:
        print("--- (asignador_turnos) ⚠️ No hay turnos válidos")
        return pd.DataFrame(columns=['Día', 'Turno', 'Empleado'])
    
    turnos_list = df_turnos['Turno'].unique().tolist()
    
    print(f"--- (asignador_turnos) Turnos disponibles: {turnos_list}")
    
    # Cargar mapeo turno->jornada si es necesario
    turnos_info = {}
    if grupo:
        turnos_info = cargar_turnos_info(grupo)
    
    # Normalizar secuencia técnico
    secuencia_tecnico_normalizada = [normalizar_jornada(j) for j in secuencia_tecnico]
    
    # Convertir empleados a enteros para consistencia
    list_empleados_int = [int(emp) for emp in list_empleados]
    
    # Obtener asignaciones históricas previas (para acoplamiento y restricciones)
    log_print("\n=== (asignador_turnos) Obteniendo asignaciones históricas previas ===", 'general')
    asignaciones_previas = obtener_asignaciones_historicas_previas(
        list_empleados=list_empleados_int,
        cargo=cargo,
        fecha_inicio=fecha_inicio,
        asignaciones_periodo_anterior=asignaciones_periodo_anterior
    )
    print(f"--- (asignador_turnos) Asignaciones previas obtenidas para {len([e for e in asignaciones_previas if asignaciones_previas[e]])} empleados")
    
    # Obtener tipo del primer día de la nueva asignación
    primer_dia_nueva = obtener_tipo_primer_dia(fecha_inicio, dias_festivos)
    log_print(f"--- (asignador_turnos) Primer día ({fecha_inicio}): {'Especial' if primer_dia_nueva['es_especial'] else 'Regular'}", 'general')
    
    # Obtener último día histórico y restricciones de acoplamiento para cada empleado
    restricciones_acoplamiento = {}
    for empleado in list_empleados_int:
        ultimo_dia_historico = obtener_ultimo_dia_historico(
            empleado=empleado,
            cargo=cargo,
            fecha_inicio=fecha_inicio,
            dias_festivos=dias_festivos,
            asignaciones_periodo_anterior=asignaciones_periodo_anterior
        )
        
        if ultimo_dia_historico:
            restriccion = aplicar_restricciones_acoplamiento(
                empleado=empleado,
                ultimo_dia_historico=ultimo_dia_historico,
                primer_dia_nueva=primer_dia_nueva,
                horarios_turnos=horarios_turnos or {},
                asignaciones_previas=asignaciones_previas,
                turnos=turnos,
                turnos_info=turnos_info
            )
            restricciones_acoplamiento[empleado] = restriccion
            log_print(f"--- (asignador_turnos) Empleado {empleado}: {restriccion['razon']}", 'general')
        else:
            restricciones_acoplamiento[empleado] = {
                'puede_asignar': True,
                'turnos_permitidos': None,
                'jornada_forzada': None,
                'razon': 'No hay asignación histórica previa'
            }
    
    # Asignar días regulares PRIMERO (si existen)
    df_resultados_regulares = pd.DataFrame(columns=['Día', 'Turno', 'Empleado'])
    asignaciones_futuras_regulares = {emp: {} for emp in list_empleados_int}
    
    # Empleados que ya fueron asignados directamente desde secuencia histórica (bloque 0, escenario regular-regular)
    empleados_asignados_directamente = set()
    resultados_directos = []  # Lista para almacenar asignaciones directas del bloque 0
    
    if list_dias:
        log_print("\n" + "="*80, 'dias_regulares')
        log_print("=== (asignador_turnos) Asignando días regulares PRIMERO ===", 'dias_regulares')
        log_print("="*80 + "\n", 'dias_regulares')
        
        # PRIMERO: Asignar directamente desde secuencia histórica para bloque 0 (escenario regular-regular)
        if 0 in dias_por_bloque:
            dias_bloque_0 = dias_por_bloque[0]
            dias_bloque_0_ordenados = sorted(dias_bloque_0)
            
            log_print("\n" + "="*80, 'dias_regulares')
            log_print("=== (asignador_turnos) ASIGNACIÓN DIRECTA: Bloque 0 (escenario regular-regular) ===", 'dias_regulares')
            log_print("="*80 + "\n", 'dias_regulares')
            
            for e_idx, empleado in enumerate(list_empleados_int):
                # EXCLUIR empleados con bajas
                if empleados_con_bajas and empleado in empleados_con_bajas:
                    continue
                
                # PRIORIDAD: Verificar si hay asignaciones directas del acoplamiento (escenario 2)
                asignaciones_directas_empleado = None
                if asignaciones_directas_acoplamiento and empleado in asignaciones_directas_acoplamiento:
                    asignaciones_directas_empleado = asignaciones_directas_acoplamiento[empleado]
                
                # Si hay asignaciones directas del acoplamiento, usarlas
                if asignaciones_directas_empleado:
                    log_print(f"--- (asignador_turnos) Empleado {empleado}: Usando asignaciones directas del acoplamiento", 'dias_regulares')
                    for dia_regular, turno_asignado in asignaciones_directas_empleado.items():
                        # Verificar que el día esté en el bloque 0
                        if dia_regular in dias_bloque_0_ordenados:
                            resultados_directos.append({
                                'Día': dia_regular,
                                'Turno': turno_asignado,
                                'Empleado': empleado
                            })
                            
                            # Actualizar asignaciones futuras para restricciones
                            asignaciones_futuras_regulares[empleado][dia_regular] = turno_asignado
                            
                            log_print(f"--- (asignador_turnos) ✅ Empleado {empleado}, día {dia_regular}: Asignado DIRECTAMENTE turno {turno_asignado} (acoplamiento)", 'dias_regulares')
                            empleados_asignados_directamente.add(empleado)
                    continue  # Saltar la lógica de secuencia histórica si ya se asignaron turnos del acoplamiento
                
                # Si hay asignaciones directas del acoplamiento, ya fueron procesadas arriba
                # Si no hay asignaciones directas pero el escenario es 2, no hacer nada más aquí
                # (las asignaciones directas ya vienen del acoplamiento)
                if escenario == 2 and not asignaciones_directas_empleado:
                    # En escenario 2, si no hay asignaciones directas para este empleado,
                    # significa que no tenía histórico, así que se asignará con CP-SAT
                                            continue
                                
                # La lógica de secuencia histórica ya no se usa aquí
                # Las asignaciones directas vienen del acoplamiento
                # Si no hay asignaciones directas para este empleado, se asignará con CP-SAT
                pass
            
            # Agregar resultados directos al DataFrame
            if resultados_directos:
                df_resultados_directos = pd.DataFrame(resultados_directos)
                df_resultados_regulares = pd.concat([df_resultados_regulares, df_resultados_directos], ignore_index=True)
                log_print(f"--- (asignador_turnos) ✅ Total asignaciones directas (bloque 0): {len(resultados_directos)}", 'dias_regulares')
        
        # ESCENARIO 2: Solo completar la semana (bloque 0), NO ejecutar CP-SAT para otros bloques
        if escenario == 2:
            log_print(f"--- (asignador_turnos) Escenario 2: Solo se completa la semana (bloque 0). No se ejecuta CP-SAT para otros bloques.", 'dias_regulares')
            # Asegurar que df_resultados_regulares tenga los resultados directos
            if df_resultados_regulares.empty and resultados_directos:
                df_resultados_regulares = pd.DataFrame(resultados_directos)
            # Saltar todo el proceso de CP-SAT y continuar solo con días especiales y bajas
        else:
            # Crear modelo de ortools para días regulares (solo si NO es escenario 2)
            # IMPORTANTE: Los empleados asignados directamente SOLO se excluyen del bloque 0,
            # pero deben participar en CP-SAT para los bloques siguientes (1, 2, etc.)
            model = cp_model.CpModel()
            
            # Identificar días del bloque 0 (ya asignados directamente)
            dias_bloque_0_asignados = set()
            if 0 in dias_por_bloque:
                dias_bloque_0_asignados = set(dias_por_bloque[0])
            
                # Variables: x[e][d][t] = 1 si el empleado e trabaja en día d y turno t
            # Para empleados asignados directamente: crear variables SOLO para días que NO están en bloque 0
            # Para otros empleados: crear variables para todos los días regulares
            x = {}
            for e_idx, empleado in enumerate(list_empleados_int):
                # EXCLUIR empleados con bajas
                if empleados_con_bajas and empleado in empleados_con_bajas:
                    continue
                
                # Si el empleado fue asignado directamente, solo crear variables para días que NO están en bloque 0
                if empleado in empleados_asignados_directamente:
                    dias_para_empleado = [d for d in list_dias if d not in dias_bloque_0_asignados]
                else:
                    dias_para_empleado = list_dias
                    
                for d in dias_para_empleado:
                    for t in turnos_list:
                        x[e_idx, d, t] = model.NewBoolVar(f"x_{empleado}_{d}_{t}")
            
                # Restricción: Asignación basada en selección equitativa
            # IMPORTANTE: Los empleados asignados directamente SOLO se excluyen del bloque 0,
            # pero participan normalmente en los bloques siguientes
            for bloque_real in sorted(set(bloques)):
                if bloque_real in dias_por_bloque:
                    dias_semana = dias_por_bloque[bloque_real]
                    
                    for e_idx, empleado in enumerate(list_empleados_int):
                        # EXCLUIR empleados con bajas (VAC, INC, LIC) del procesamiento de días regulares
                        if empleados_con_bajas and empleado in empleados_con_bajas:
                            log_print(f"--- (asignador_turnos) Empleado {empleado}: EXCLUIDO de días regulares (tiene baja: {empleados_con_bajas[empleado].get('tipo', 'DESCONOCIDO')})", 'dias_regulares')
                            continue  # Saltar este empleado, ya se asignará en la sección de bajas
                        
                        # EXCLUIR empleados asignados directamente SOLO del bloque 0
                        # Para bloques siguientes (1, 2, etc.), estos empleados SÍ participan en CP-SAT
                        if bloque_real == 0 and empleado in empleados_asignados_directamente:
                            log_print(f"--- (asignador_turnos) Empleado {empleado}: EXCLUIDO de CP-SAT para bloque 0 (ya asignado directamente desde secuencia histórica)", 'dias_regulares')
                            continue  # Saltar este empleado solo para bloque 0
                        
                        # Verificar que el empleado tenga variables en el modelo para los días de este bloque
                        tiene_variables = any((e_idx, d, t) in x for d in dias_semana for t in turnos_list)
                        if not tiene_variables:
                            continue  # Saltar si no tiene variables para este bloque
                        
                        # Obtener posición inicial del empleado (ya asignada por seleccionador_equitativo)
                        posicion_inicial = dict_selec_equitativo_secuencia.get(empleado, 0)
                        
                        # Calcular la jornada requerida para este bloque según la secuencia calculada
                        # Bloque 0: posición + 1 (pero estos empleados ya fueron asignados directamente)
                        # Bloque 1: posición + bloque + 1
                        # Bloque 2: posición + bloque + 1
                        # etc.
                        if bloque_real == 0:
                            posicion_turno = (posicion_inicial + 1) % len(secuencia_tecnico_normalizada)
                        else:
                            posicion_turno = (posicion_inicial + bloque_real + 1) % len(secuencia_tecnico_normalizada)
                        
                        jornada_requerida = secuencia_tecnico_normalizada[posicion_turno]
                        
                        # Obtener turnos disponibles para esta jornada
                        turnos_jornada = mapear_jornada_a_turnos(jornada_requerida, turnos, turnos_info)
                        
                        # Aplicar restricciones de turnos permitidos si existen (solo para bloque 0, primer día)
                        # Esto es para restricciones de 12h que no tienen jornada_forzada
                        if bloque_real == 0 and empleado in restricciones_acoplamiento:
                            restriccion = restricciones_acoplamiento[empleado]
                            
                            # Si hay turnos permitidos específicos (restricción 12h), usar solo esos para el primer día
                            if restriccion.get('turnos_permitidos') and not restriccion.get('jornada_forzada'):
                                turnos_permitidos = [t for t in restriccion['turnos_permitidos'] if t in turnos_list]
                                if turnos_permitidos:
                                    # Aplicar solo al primer día del bloque 0
                                    primer_dia_bloque_0 = min(dias_semana) if dias_semana else None
                                    if primer_dia_bloque_0:
                                        turnos_variables_primer = [x[e_idx, primer_dia_bloque_0, t] for t in turnos_permitidos if (e_idx, primer_dia_bloque_0, t) in x]
                                        if turnos_variables_primer:
                                            model.Add(sum(turnos_variables_primer) == 1)
                                        
                                        for t in turnos_list:
                                            if (e_idx, primer_dia_bloque_0, t) in x and t not in turnos_permitidos:
                                                model.Add(x[e_idx, primer_dia_bloque_0, t] == 0)
                                        
                                        # Para los demás días, usar jornada normal
                                        dias_restantes = [d for d in dias_semana if d != primer_dia_bloque_0]
                                        if dias_restantes and turnos_jornada:
                                            for dia in dias_restantes:
                                                turnos_variables = [x[e_idx, dia, t] for t in turnos_jornada if t in turnos_list and (e_idx, dia, t) in x]
                                                if turnos_variables:
                                                    model.Add(sum(turnos_variables) == 1)
                                                
                                                for t in turnos_list:
                                                    if (e_idx, dia, t) in x and t not in turnos_jornada:
                                                        model.Add(x[e_idx, dia, t] == 0)
                                        continue  # Ya aplicamos restricciones, continuar con siguiente empleado
                        
                        # Aplicar restricciones normalmente (jornada requerida según posición)
                        # La posición ya garantiza la jornada correcta (noche si se requiere)
                        if turnos_jornada:
                            for dia in dias_semana:
                                turnos_variables = [x[e_idx, dia, t] for t in turnos_jornada if t in turnos_list and (e_idx, dia, t) in x]
                                if turnos_variables:
                                    model.Add(sum(turnos_variables) == 1)
                                
                                for t in turnos_list:
                                    if (e_idx, dia, t) in x and t not in turnos_jornada:
                                        model.Add(x[e_idx, dia, t] == 0)
                        else:
                            log_print(f"--- (asignador_turnos) ⚠️ Empleado {empleado}, bloque {bloque_real}: No hay turnos disponibles para jornada {jornada_requerida}", 'dias_regulares')
            
            # Restricción: Validar restricción de 12h para bloque 0 (primera semana)
            # Aplicar para escenarios que requieren restricción de 12h
            if 0 in dias_por_bloque and horarios_turnos:
                dias_bloque_0 = dias_por_bloque[0]
                if dias_bloque_0:
                    primer_dia_bloque_0 = min(dias_bloque_0)  # Primer día regular del bloque 0
                    
                    for e_idx, empleado in enumerate(list_empleados_int):
                        # EXCLUIR empleados con bajas de la restricción de 12h
                        if empleados_con_bajas and empleado in empleados_con_bajas:
                            continue  # Saltar empleados con bajas
                        
                        # EXCLUIR empleados ya asignados directamente desde secuencia histórica
                        if empleado in empleados_asignados_directamente:
                            continue  # Saltar empleados asignados directamente
                        
                        # Verificar que el empleado tenga variables en el modelo
                        tiene_variables = any((e_idx, primer_dia_bloque_0, t) in x for t in turnos_list)
                        if not tiene_variables:
                            continue  # Saltar si no tiene variables
                        
                        if empleado not in restricciones_acoplamiento:
                            continue
                        
                        restriccion = restricciones_acoplamiento[empleado]
                        
                        # Si la restricción requiere validación de 12h (no tiene jornada_forzada ni turnos_permitidos específicos)
                        if (not restriccion.get('jornada_forzada') and 
                            not restriccion.get('turnos_permitidos') and
                            restriccion.get('razon', '').find('12h') != -1):
                                
                                # Obtener último día histórico
                                ultimo_dia_historico = obtener_ultimo_dia_historico(
                                    empleado=empleado,
                                    cargo=cargo,
                                    fecha_inicio=fecha_inicio,
                                    dias_festivos=dias_festivos,
                                    asignaciones_periodo_anterior=asignaciones_periodo_anterior
                                )
                                
                                if ultimo_dia_historico and ultimo_dia_historico.get('turno'):
                                    turno_historico = ultimo_dia_historico['turno']
                                    
                                    # Filtrar turnos que no cumplan restricción de 12h
                                    turnos_permitidos_12h = []
                                    for turno_candidato in turnos_list:
                                        if turno_candidato in horarios_turnos:
                                            # Verificar si el turno cumple la restricción de 12h
                                            # Para días regulares, usamos una lógica similar a aplicar_restriccion_12h_dias_especiales
                                            puede_asignar = True
                                            
                                            if turno_historico != 'DES' and turno_historico in horarios_turnos:
                                                fin_turno_historico = horarios_turnos[turno_historico].get('fin')
                                                inicio_turno_candidato = horarios_turnos[turno_candidato].get('inicio')
                                                
                                                if fin_turno_historico and inicio_turno_candidato:
                                                    fecha_historico_dt = datetime.strptime(ultimo_dia_historico['fecha'], '%Y-%m-%d')
                                                    fecha_primer_dia_dt = datetime.strptime(primer_dia_bloque_0, '%Y-%m-%d')
                                                    
                                                    fin_turno_historico_dt = datetime.combine(fecha_historico_dt.date(), fin_turno_historico)
                                                    inicio_turno_historico = horarios_turnos[turno_historico].get('inicio', fin_turno_historico)
                                                    
                                                    # Si el turno termina después de medianoche, ajustar al día siguiente
                                                    if fin_turno_historico < inicio_turno_historico:
                                                        fin_turno_historico_dt += timedelta(days=1)
                                                    
                                                    inicio_turno_candidato_dt = datetime.combine(fecha_primer_dia_dt.date(), inicio_turno_candidato)
                                                    
                                                    horas_entre_turnos = (inicio_turno_candidato_dt - fin_turno_historico_dt).total_seconds() / 3600
                                                    
                                                    if horas_entre_turnos >= 12:
                                                        turnos_permitidos_12h.append(turno_candidato)
                                                        puede_asignar = False  # Ya lo agregamos
                                            
                                            if puede_asignar and turno_candidato not in turnos_permitidos_12h:
                                                # Si no se pudo validar con horarios, permitir el turno
                                                turnos_permitidos_12h.append(turno_candidato)
                                    
                                    # Si hay turnos permitidos, restringir a solo esos turnos para el primer día
                                    if turnos_permitidos_12h:
                                        # Para el primer día del bloque 0, solo permitir turnos que cumplan 12h
                                        for t in turnos_list:
                                            if (e_idx, primer_dia_bloque_0, t) in x and t not in turnos_permitidos_12h:
                                                model.Add(x[e_idx, primer_dia_bloque_0, t] == 0)
                                        log_print(f"--- (asignador_turnos) Empleado {empleado}: Restricción 12h aplicada en bloque 0. Turnos permitidos: {turnos_permitidos_12h}", 'dias_regulares')
                                    else:
                                        # Si no hay turnos que cumplan 12h, permitir todos (no bloquear)
                                        log_print(f"--- (asignador_turnos) Empleado {empleado}: No se encontraron turnos que cumplan 12h, permitiendo todos los turnos", 'dias_regulares')
            
            # Restricción: Cada turno debe asignarse exactamente la cantidad especificada por día
            # IMPORTANTE: Los empleados asignados directamente SOLO están excluidos del bloque 0,
            # pero participan normalmente en los bloques siguientes
            # Por lo tanto, solo restar las asignaciones directas del bloque 0 de las cantidades requeridas
            
            # Identificar días del bloque 0
            dias_bloque_0_set = set()
            if 0 in dias_por_bloque:
                dias_bloque_0_set = set(dias_por_bloque[0])
            
            
            for d in list_dias:
                for t in turnos_list:
                    # Obtener cantidad requerida para este turno
                    turno_row = df_turnos[df_turnos['Turno'] == t]
                    if not turno_row.empty:
                        cantidad_requerida = turno_row.iloc[0]['Cantidad']
                        
                        # Contar cuántos empleados ya fueron asignados directamente a este turno en este día
                        asignados_directos_turno = sum(1 for r in resultados_directos 
                                                       if r['Día'] == d and r['Turno'] == t)
                        
                        # La cantidad que debe asignar CP-SAT es la requerida menos los ya asignados directamente
                        # IMPORTANTE: Solo restar asignaciones directas si el día está en el bloque 0
                        if d in dias_bloque_0_set:
                            cantidad_cp_sat = cantidad_requerida - asignados_directos_turno
                        else:
                            # Para bloques siguientes, no restar asignaciones directas (esos empleados participan en CP-SAT)
                            cantidad_cp_sat = cantidad_requerida
                            asignados_directos_turno = 0
                        
                        # Suma de asignaciones de este turno en este día debe ser igual a la cantidad requerida
                        # Incluir TODOS los empleados sin bajas (incluyendo los asignados directamente para bloques > 0)
                        variables_turno_dia = []
                        for e_idx, empleado in enumerate(list_empleados_int):
                            # EXCLUIR solo empleados con bajas
                            if empleados_con_bajas and empleado in empleados_con_bajas:
                                continue
                            # Incluir variable si existe (puede que no exista si el empleado fue asignado directamente y el día está en bloque 0)
                            if (e_idx, d, t) in x:
                                variables_turno_dia.append(x[e_idx, d, t])
                        
                        if variables_turno_dia:
                            if cantidad_cp_sat > 0:
                                model.Add(sum(variables_turno_dia) == cantidad_cp_sat)
                            elif cantidad_cp_sat == 0:
                                # Si ya se cumplió la cantidad con asignaciones directas (solo para bloque 0), forzar que nadie más tenga este turno
                                for var in variables_turno_dia:
                                    model.Add(var == 0)
                            else:
                                log_print(f"--- (asignador_turnos) ⚠️ ERROR: Cantidad CP-SAT negativa para turno {t} en día {d}: {cantidad_cp_sat}", 'dias_regulares')
            
            # Restricción: Cada empleado (sin bajas) debe tener exactamente un turno por día
            # IMPORTANTE: Incluir empleados asignados directamente para bloques > 0
            for e_idx, empleado in enumerate(list_empleados_int):
                # EXCLUIR solo empleados con bajas
                if empleados_con_bajas and empleado in empleados_con_bajas:
                    continue
                
                for d in list_dias:
                    # Si el empleado fue asignado directamente y el día está en bloque 0, no crear restricción (ya está asignado)
                    if empleado in empleados_asignados_directamente and d in dias_bloque_0_set:
                        continue
                    
                    variables_empleado_dia = [x[e_idx, d, t] for t in turnos_list if (e_idx, d, t) in x]
                    if variables_empleado_dia:
                        model.Add(sum(variables_empleado_dia) == 1)
            
            # Resolver
            solver = cp_model.CpSolver()
            empleados_sin_bajas_count = len([e for e in list_empleados_int if not (empleados_con_bajas and e in empleados_con_bajas)])
            log_print(f"--- (asignador_turnos) Resolviendo modelo de días regulares...", 'dias_regulares')
            log_print(f"--- (asignador_turnos) Días regulares a asignar: {len(list_dias)}", 'dias_regulares')
            log_print(f"--- (asignador_turnos) Empleados totales: {len(list_empleados_int)}", 'dias_regulares')
            log_print(f"--- (asignador_turnos) Empleados sin bajas (participando en asignación): {empleados_sin_bajas_count}", 'dias_regulares')
            if empleados_con_bajas:
                log_print(f"--- (asignador_turnos) Empleados con bajas (excluidos): {len(empleados_con_bajas)}", 'dias_regulares')
            log_print(f"--- (asignador_turnos) Turnos disponibles: {len(turnos_list)}", 'dias_regulares')
            
            # Contar empleados con restricciones de acoplamiento
            
            status = solver.Solve(model)
    
            # Log del estado de la solución
            if status == cp_model.OPTIMAL:
                log_print(f"--- (asignador_turnos) ✅ Solución ÓPTIMA encontrada", 'dias_regulares')
            elif status == cp_model.FEASIBLE:
                log_print(f"--- (asignador_turnos) ✅ Solución FACTIBLE encontrada", 'dias_regulares')
            elif status == cp_model.INFEASIBLE:
                log_print(f"--- (asignador_turnos) ❌ Modelo INFACTIBLE - No se puede encontrar solución", 'dias_regulares')
                log_print(f"--- (asignador_turnos) Posibles causas:", 'dias_regulares')
                log_print(f"--- (asignador_turnos)   - Restricciones de acoplamiento demasiado restrictivas", 'dias_regulares')
                log_print(f"--- (asignador_turnos)   - No hay suficientes turnos para cumplir cantidades requeridas", 'dias_regulares')
                log_print(f"--- (asignador_turnos)   - Conflictos entre restricciones de jornada y disponibilidad de turnos", 'dias_regulares')
            elif status == cp_model.MODEL_INVALID:
                log_print(f"--- (asignador_turnos) ❌ Modelo INVÁLIDO", 'dias_regulares')
            else:
                log_print(f"--- (asignador_turnos) ❌ Estado desconocido: {status}", 'dias_regulares')
            
            if status == cp_model.OPTIMAL or status == cp_model.FEASIBLE:
                # Construir resultados en una lista (solo días regulares)
                # IMPORTANTE: Solo excluir empleados asignados directamente del bloque 0
                # Para bloques siguientes, estos empleados SÍ participan en CP-SAT
                resultados_cpsat = []
                dias_fuera_periodo_asignados = 0
                for d in list_dias:
                    for t in turnos_list:
                        for e_idx, empleado in enumerate(list_empleados_int):
                            # EXCLUIR empleados con bajas
                            if empleados_con_bajas and empleado in empleados_con_bajas:
                                continue
                            
                            # EXCLUIR empleados asignados directamente SOLO si el día está en el bloque 0
                            if empleado in empleados_asignados_directamente and d in dias_bloque_0_set:
                                continue
                            
                            # Verificar que la variable exista antes de acceder
                            if (e_idx, d, t) in x:
                                if solver.Value(x[e_idx, d, t]) == 1:
                                    resultados_cpsat.append({
                                        'Día': d,
                                        'Turno': t,
                                        'Empleado': empleado
                                    })
                                    # Contar días fuera del período asignados
                                    if fecha_fin_es_especial:
                                        fecha_dt = datetime.strptime(d, '%Y-%m-%d')
                                        if fecha_dt > fecha_fin_dt:
                                            dias_fuera_periodo_asignados += 1
            
                # Convertir resultados de CP-SAT a DataFrame y combinarlos con resultados directos
                if resultados_cpsat:
                    df_resultados_cpsat = pd.DataFrame(resultados_cpsat)
                    if fecha_fin_es_especial and dias_fuera_periodo_asignados > 0:
                        print(f"--- (asignador_turnos) ✅ CP-SAT asignó {dias_fuera_periodo_asignados} asignaciones para días fuera del período")
                    # Combinar con resultados directos (si existen)
                    if not df_resultados_regulares.empty:
                        df_resultados_regulares = pd.concat([df_resultados_regulares, df_resultados_cpsat], ignore_index=True)
                    else:
                        df_resultados_regulares = df_resultados_cpsat
                    
                    # Eliminar duplicados (mantener los resultados directos que tienen prioridad)
                    # Si hay duplicados, mantener el primero (que serían los resultados directos)
                    df_resultados_regulares = df_resultados_regulares.drop_duplicates(subset=['Día', 'Empleado'], keep='first')
            else:
                # Si el modelo no es factible, pero tenemos resultados directos, mantenerlos
                if resultados_directos:
                    log_print(f"--- (asignador_turnos) ⚠️ Modelo no factible, pero manteniendo {len(resultados_directos)} asignaciones directas", 'dias_regulares')
                    if df_resultados_regulares.empty:
                        df_resultados_regulares = pd.DataFrame(resultados_directos)
                    else:
                        df_resultados_regulares = pd.concat([df_resultados_regulares, pd.DataFrame(resultados_directos)], ignore_index=True)
            
            # Si no hay resultados de CP-SAT, df_resultados_regulares ya contiene los resultados directos
            total_asignaciones = len(df_resultados_regulares)
            resultados_cpsat_count = len(resultados_cpsat) if 'resultados_cpsat' in locals() else 0
            log_print(f"--- (asignador_turnos) ✅ Solución encontrada para días regulares: {total_asignaciones} asignaciones (directas: {len(resultados_directos)}, CP-SAT: {resultados_cpsat_count})", 'dias_regulares')
            
            # Verificar si el modelo no fue factible
            if status != cp_model.OPTIMAL and status != cp_model.FEASIBLE:
                log_print("--- (asignador_turnos) ❌ No se pudo encontrar una solución factible para días regulares", 'dias_regulares')
                log_print(f"--- (asignador_turnos) Estado del solver: {status}", 'dias_regulares')
                if status == cp_model.INFEASIBLE:
                    log_print("--- (asignador_turnos) El modelo es INFACTIBLE. Posibles causas:", 'dias_regulares')
                    log_print("--- (asignador_turnos)   1. Restricciones de acoplamiento demasiado restrictivas", 'dias_regulares')
                    log_print("--- (asignador_turnos)   2. No hay suficientes turnos para cumplir las cantidades requeridas", 'dias_regulares')
                    log_print("--- (asignador_turnos)   3. Conflictos entre restricciones de jornada y disponibilidad", 'dias_regulares')
                    log_print("--- (asignador_turnos)   4. Empleados sin turnos disponibles para su jornada asignada", 'dias_regulares')
            
            # Log adicional para verificar el contenido del DataFrame
    
    # Convertir DataFrame de días regulares a diccionario de asignaciones futuras
    # para usar en la validación de días especiales (tanto si el modelo fue factible como si no)
    # IMPORTANTE: Incluir TODOS los días asignados, incluso los que están fuera del período original
    # (si el período termina en día especial, estos días son necesarios para validar los días especiales finales)
    if not df_resultados_regulares.empty:
        dias_fuera_periodo_incluidos = 0
        for _, row in df_resultados_regulares.iterrows():
            empleado = row['Empleado']
            fecha = row['Día']
            turno = row['Turno']
            if empleado not in asignaciones_futuras_regulares:
                asignaciones_futuras_regulares[empleado] = {}
            # Asegurar que la fecha esté en formato string 'YYYY-MM-DD'
            if isinstance(fecha, pd.Timestamp):
                fecha = fecha.strftime('%Y-%m-%d')
            elif not isinstance(fecha, str):
                fecha = str(fecha)
            
            # Verificar si esta fecha está fuera del período original (solo para logging)
            if fecha_fin_es_especial:
                fecha_dt = datetime.strptime(fecha, '%Y-%m-%d')
                if fecha_dt > fecha_fin_dt:
                    dias_fuera_periodo_incluidos += 1
            
            asignaciones_futuras_regulares[empleado][fecha] = turno
            # Debug: mostrar asignaciones para el empleado problemático
            if empleado == 1022925636:
                print(f"--- (asignador_turnos) DEBUG - Empleado {empleado}: {fecha} -> {turno}")
        
        print(f"--- (asignador_turnos) Asignaciones futuras regulares preparadas para validación de días especiales")
        print(f"--- (asignador_turnos) Total empleados con asignaciones futuras: {len(asignaciones_futuras_regulares)}")
        total_asignaciones_futuras = sum(len(fechas) for fechas in asignaciones_futuras_regulares.values())
        print(f"--- (asignador_turnos) Total asignaciones futuras: {total_asignaciones_futuras}")
        if fecha_fin_es_especial:
            if dias_fuera_periodo_incluidos > 0:
                print(f"--- (asignador_turnos) ✅ Incluidas {dias_fuera_periodo_incluidos} asignaciones de días fuera del período (necesarias para validar días especiales finales)")
                # Mostrar ejemplo de fechas fuera del período
                fechas_fuera = []
                for emp_id, fechas_dict in asignaciones_futuras_regulares.items():
                    for fecha_str in fechas_dict.keys():
                        fecha_dt = datetime.strptime(fecha_str, '%Y-%m-%d')
                        if fecha_dt > fecha_fin_dt:
                            fechas_fuera.append(fecha_str)
                            if len(fechas_fuera) >= 5:
                                break
                    if len(fechas_fuera) >= 5:
                        break
                if fechas_fuera:
                    print(f"--- (asignador_turnos) Ejemplo de fechas fuera del período en asignaciones_futuras_regulares: {fechas_fuera[:5]}")
            else:
                print(f"--- (asignador_turnos) ⚠️ ADVERTENCIA: No se incluyeron asignaciones de días fuera del período, pero el período termina en día especial")
                print(f"--- (asignador_turnos) Esto puede causar problemas al validar días especiales finales")
        # Mostrar ejemplo de asignaciones para debugging
        if asignaciones_futuras_regulares:
            ejemplo_empleado = list(asignaciones_futuras_regulares.keys())[0]
            ejemplo_fechas = list(asignaciones_futuras_regulares[ejemplo_empleado].keys())[:3]
            print(f"--- (asignador_turnos) Ejemplo - Empleado {ejemplo_empleado}: {ejemplo_fechas}")
    
    # ========================================================================
    # FILTRAR df_resultados_regulares PARA EXCLUIR DÍAS FUERA DEL PERÍODO
    # IMPORTANTE: Esto se hace DESPUÉS de preparar asignaciones_futuras_regulares
    # (que sí necesita los días fuera del período para validar días especiales)
    # pero ANTES de combinar con días especiales y bajas
    # ========================================================================
    if fecha_fin_es_especial and not df_resultados_regulares.empty:
        print(f"--- (asignador_turnos) Filtrando df_resultados_regulares para excluir días fuera del período...")
        antes_filtro = len(df_resultados_regulares)
        
        # Convertir columna 'Día' a datetime si es necesario
        if 'Día' in df_resultados_regulares.columns:
            # Crear columna temporal con datetime para filtrar
            df_resultados_regulares['Día_dt'] = pd.to_datetime(df_resultados_regulares['Día'])
            
            # Filtrar solo días dentro del período original (fecha_inicio a fecha_fin)
            df_resultados_regulares = df_resultados_regulares[
                (df_resultados_regulares['Día_dt'] >= fecha_inicio_dt) & 
                (df_resultados_regulares['Día_dt'] <= fecha_fin_dt)
            ].copy()
            
            # Eliminar columna temporal
            df_resultados_regulares = df_resultados_regulares.drop(columns=['Día_dt'])
            
            despues_filtro = len(df_resultados_regulares)
            print(f"--- (asignador_turnos) df_resultados_regulares filtrado: {antes_filtro} -> {despues_filtro} (eliminadas {antes_filtro - despues_filtro} filas fuera del período)")
    
    # ========================================================================
    # ASIGNAR TURNOS DE BAJAS (VAC, INC, LIC) A EMPLEADOS CON BAJAS
    # ========================================================================
    df_resultados_bajas = pd.DataFrame(columns=['Día', 'Turno', 'Empleado'])
    if empleados_con_bajas:
        log_print("\n" + "="*80, 'general')
        log_print("=== (asignador_turnos) Asignando turnos de bajas (VAC, INC, LIC) ===", 'general')
        log_print("="*80 + "\n", 'general')
        fecha_actual = fecha_inicio_dt
        resultados_bajas = []
        
        while fecha_actual <= fecha_fin_dt:
            fecha_str = fecha_actual.strftime('%Y-%m-%d')
            
            for empleado_id, info_baja in empleados_con_bajas.items():
                empleado_id_int = int(empleado_id)
                tipo_baja = info_baja.get('tipo', 'DESCONOCIDO')
                fechas_baja = info_baja.get('fechas', [])
                
                # Verificar si esta fecha está en el rango de la baja
                if fecha_str in fechas_baja:
                    # Determinar el turno según el tipo de baja
                    if tipo_baja == 'vacaciones' or tipo_baja == 'VAC':
                        turno_baja = 'VAC'
                    elif tipo_baja == 'incapacidades' or tipo_baja == 'INC':
                        turno_baja = 'INC'
                    elif tipo_baja == 'licencias' or tipo_baja == 'LIC':
                        turno_baja = 'LIC'
                    else:
                        # Si hay múltiples razones (ej: vacaciones e incapacidades), priorizar INC
                        if 'incapacidades' in tipo_baja.lower() or 'INC' in tipo_baja:
                            turno_baja = 'INC'
                        elif 'vacaciones' in tipo_baja.lower() or 'VAC' in tipo_baja:
                            turno_baja = 'VAC'
                        elif 'licencias' in tipo_baja.lower() or 'LIC' in tipo_baja:
                            turno_baja = 'LIC'
                        else:
                            turno_baja = 'VAC'  # Por defecto
                    
                    resultados_bajas.append({
                        'Día': fecha_str,
                        'Turno': turno_baja,
                        'Empleado': empleado_id_int
                    })
                    log_print(f"--- (asignador_turnos) Empleado {empleado_id_int}: {fecha_str} → {turno_baja}", 'general')
            
            fecha_actual += timedelta(days=1)
        
        if resultados_bajas:
            df_resultados_bajas = pd.DataFrame(resultados_bajas)
            log_print(f"--- (asignador_turnos) ✅ Total asignaciones de bajas: {len(resultados_bajas)}", 'general')
        else:
            log_print(f"--- (asignador_turnos) ⚠️ No se encontraron fechas de bajas en el período", 'general')
    
    # Asignar días especiales DESPUÉS (si existen)
    df_resultados_especiales = pd.DataFrame(columns=['Día', 'Turno', 'Empleado'])
    if list_dias_especiales and turnos_finesemana and horarios_turnos:
        log_print("\n" + "="*80, 'dias_especiales')
        log_print("=== (asignador_turnos) Asignando días especiales ===", 'dias_especiales')
        log_print("="*80 + "\n", 'dias_especiales')
        
        # Calcular scoring de fines de semana
        scoring_finesemana = calcular_scoring_finesemana(
            list_empleados=list_empleados_int,
            cargo=cargo,
            fecha_limite=fecha_inicio_dt,
            horarios_turnos=horarios_turnos,
            dias_festivos=dias_festivos or []
        )
        
        # Asignar turnos para días especiales (usando asignaciones futuras regulares y previas)
        df_resultados_especiales = asignar_turnos_finesemana(
            list_empleados=list_empleados_int,
            turnos_finesemana=turnos_finesemana,
            dias_festivos=dias_festivos or [],
            fecha_inicio=fecha_inicio,
            fecha_fin=fecha_fin,
            cargo=cargo,
            grupo=grupo or '',
            horarios_turnos=horarios_turnos,
            scoring_finesemana=scoring_finesemana,
            asignaciones_futuras_regulares=asignaciones_futuras_regulares,
            asignaciones_previas=asignaciones_previas
        )
        
        log_print(f"--- (asignador_turnos) Asignaciones especiales generadas: {len(df_resultados_especiales)}", 'dias_especiales')
        
        # Recopilar errores de asignación de días especiales
        errores_especiales = df_resultados_especiales.attrs.get('errores', []) if hasattr(df_resultados_especiales, 'attrs') else []
        if errores_especiales:
            log_print(f"--- (asignador_turnos) ⚠️ Se encontraron {len(errores_especiales)} errores en días especiales", 'dias_especiales')
    
    # Recopilar todos los errores
    errores_totales = []
    if not df_resultados_especiales.empty and hasattr(df_resultados_especiales, 'attrs'):
        errores_especiales = df_resultados_especiales.attrs.get('errores', [])
        errores_totales.extend(errores_especiales)
    
    # Combinar asignaciones regulares, especiales y bajas
    dfs_a_combinar = []
    if not df_resultados_regulares.empty:
        dfs_a_combinar.append(df_resultados_regulares)
    if not df_resultados_especiales.empty:
        dfs_a_combinar.append(df_resultados_especiales)
    if not df_resultados_bajas.empty:
        dfs_a_combinar.append(df_resultados_bajas)
        log_print(f"--- (asignador_turnos) Agregando {len(df_resultados_bajas)} asignaciones de bajas al resultado final", 'general')
    
    if dfs_a_combinar:
        print(f"--- (asignador_turnos) Combinando {len(dfs_a_combinar)} DataFrames de asignaciones")
        df_result_temp = pd.concat(dfs_a_combinar, ignore_index=True)
    else:
        print("--- (asignador_turnos) ⚠️ No hay asignaciones generadas")
        df_vacio = pd.DataFrame(columns=['Empleado', 'NombreEmpleado', 'Cargo'])
        df_vacio.attrs = {'errores': errores_totales}
        return df_vacio
    
    if df_result_temp.empty:
        print("--- (asignador_turnos) ⚠️ No hay asignaciones generadas")
        return pd.DataFrame(columns=['Empleado', 'NombreEmpleado', 'Cargo'])
    
    print(f"--- (asignador_turnos) ✅ Total asignaciones (regulares + especiales): {len(df_result_temp)}")
    
    # Agregar columna Cargo
    df_result_temp["Cargo"] = cargo
    
    # Obtener información de empleados desde la base de datos
    empleados_queryset = Empleado.objects.filter(
        cod_empleado__in=list_empleados_int
    ).values('cod_empleado', 'nombre_empleado')
    
    df_empleados = pd.DataFrame(list(empleados_queryset))
    
    if not df_empleados.empty:
        # Renombrar columnas para el mapeo
        df_empleados = df_empleados.rename(columns={
            'cod_empleado': 'CodEmpleado',
            'nombre_empleado': 'NombreEmpleado'
        })
        
        # Mapear NombreEmpleado
        df_result_temp['NombreEmpleado'] = df_result_temp['Empleado'].map(
            df_empleados.set_index("CodEmpleado")["NombreEmpleado"]
        )
    else:
        # Si no se encuentran empleados, usar el código como nombre
        df_result_temp['NombreEmpleado'] = df_result_temp['Empleado'].astype(str)
        print("--- (asignador_turnos) ⚠️ No se encontraron nombres de empleados en la BD")
    
    # Guardar errores antes del pivot (pueden perderse durante el pivot)
    errores_guardados = []
    if hasattr(df_result_temp, 'attrs') and 'errores' in df_result_temp.attrs:
        errores_guardados = df_result_temp.attrs['errores']
        print(f"--- (asignador_turnos) Guardando {len(errores_guardados)} errores antes del pivot")
    
    # Pivotar el DataFrame
    df_result_temp = df_result_temp.pivot_table(
        index=['Empleado', 'NombreEmpleado', 'Cargo'],
        columns='Día',
        values='Turno',
        aggfunc=lambda x: ' '.join(x)  # Si hay más de un turno en un día para la misma persona
    )
    
    # Resetear índice primero para que las columnas de índice se conviertan en columnas normales
    df_result_temp.reset_index(inplace=True)
    
    # Ordenar las columnas de fechas cronológicamente
    # Las columnas de índice ahora son columnas normales
    columnas_indice = ['Empleado', 'NombreEmpleado', 'Cargo']
    columnas_fechas = [col for col in df_result_temp.columns if col not in columnas_indice]
    
    # Ordenar fechas cronológicamente
    columnas_fechas_ordenadas = sorted(
        columnas_fechas,
        key=lambda x: datetime.strptime(x, '%Y-%m-%d')
    )
    
    # Reorganizar DataFrame: primero columnas de índice, luego fechas ordenadas
    columnas_finales = columnas_indice + columnas_fechas_ordenadas
    df_result_temp = df_result_temp[columnas_finales]
    
    # Reemplazar NaN con None para que JSON pueda serializarlo correctamente
    df_result_temp = df_result_temp.where(pd.notna(df_result_temp), None)
    
    # Restaurar errores después del pivot (se perdieron durante el pivot)
    errores_finales = errores_guardados if errores_guardados else errores_totales
    
    # Agregar errores como atributo al DataFrame final
    if not hasattr(df_result_temp, 'attrs'):
        df_result_temp.attrs = {}
    df_result_temp.attrs['errores'] = errores_finales
    
    if errores_finales:
        print(f"--- (asignador_turnos) ⚠️ Total de errores encontrados: {len(errores_finales)}")
        print(f"--- (asignador_turnos) DEBUG: Errores guardados en attrs: {len(df_result_temp.attrs.get('errores', []))}")
    
    print(f"--- (asignador_turnos) Resultados pivotados: {df_result_temp.shape}")
    return df_result_temp
