"""
Utilidades para el cálculo de rotación de turnos por patrón.
"""
import pandas as pd
import math
from functools import reduce
import logging

logger = logging.getLogger(__name__)


def normalizar_jornada(jornada: str) -> str:
    """
    Normaliza el nombre de la jornada a un formato estándar.
    
    Parámetros:
    - jornada: str, nombre de la jornada (ej: "Noche", "Día", "Tarde", "Mañana")
    
    Retorna:
    - str, jornada normalizada (noche, dia, tarde, manana)
    """
    jornada_lower = str(jornada).lower().strip()
    
    if 'noche' in jornada_lower:
        return 'noche'
    elif 'dia' in jornada_lower or 'día' in jornada_lower:
        return 'dia'
    elif 'tarde' in jornada_lower:
        return 'tarde'
    elif 'mañana' in jornada_lower or 'manana' in jornada_lower:
        return 'manana'
    else:
        return jornada_lower


def mapear_turnos_a_jornadas(turnos: list, turnos_info: dict = None) -> pd.DataFrame:
    """
    Mapea turnos a jornadas y agrupa las cantidades por jornada.
    
    Parámetros:
    - turnos: list, lista de diccionarios con 'turno', 'cantidad' y opcionalmente 'jornada'
    - turnos_info: dict (opcional), diccionario con información de turnos {turno: jornada}
                   Se usa como respaldo si la jornada no viene en turnos
    
    Retorna:
    - pd.DataFrame con columnas ['Jornada', 'Cantidad']
    """
    jornadas_dict = {}
    
    for turno_data in turnos:
        turno = turno_data.get('turno', '')
        cantidad = turno_data.get('cantidad', 0)
        
        if not turno or cantidad <= 0:
            continue
        
        # Obtener jornada: primero del turno_data, luego de turnos_info como respaldo
        jornada_raw = turno_data.get('jornada', '')
        if not jornada_raw and turnos_info:
            jornada_raw = turnos_info.get(turno, '')
        
        if not jornada_raw:
            # Si no se encuentra jornada, usar el nombre del turno como jornada
            jornada_raw = turno
        
        jornada = normalizar_jornada(jornada_raw)
        
        # Agrupar cantidades por jornada
        if jornada in jornadas_dict:
            jornadas_dict[jornada] += cantidad
        else:
            jornadas_dict[jornada] = cantidad
    
    # Crear DataFrame
    if not jornadas_dict:
        return pd.DataFrame(columns=['Jornada', 'Cantidad'])
    
    df_jornadas = pd.DataFrame([
        {'Jornada': jornada, 'Cantidad': cantidad}
        for jornada, cantidad in jornadas_dict.items()
    ])
    
    return df_jornadas


def ciclo_rotacion_patron(df_turnos: pd.DataFrame, empleados: int, turnos_info: dict = None):
    """
    Genera la secuencia equitativa de turnos y calcula su longitud.
    Genera dos secuencias: una con mapeo al comienzo y otra con mapeo al final.
    Solo retorna la segunda secuencia si es diferente a la primera.
    
    Parámetros:
    - df_turnos: DataFrame con columnas ['Turno', 'Cantidad'] o ['Jornada', 'Cantidad']
    - empleados: int, número total de empleados
    - turnos_info: dict (opcional), diccionario con información de turnos {turno: jornada}
                   Se usa para mapear turnos a jornadas
    
    Retorna:
    - longitud_secuencia: int, número de semanas del ciclo (longitud de la secuencia)
    - secuencia: list, secuencia de jornadas que se repite de manera equitativa (mapeada al final)
    - secuencia_madre: list, secuencia original de jornadas antes de aplicar duración (mapeada al final)
    - secuencia_alternativa: list o None, secuencia con mapeo al comienzo (solo si es diferente)
    - secuencia_madre_alternativa: list o None, secuencia madre con mapeo al comienzo (solo si es diferente)
    
    Lanza:
    - ValueError: si hay errores de validación
    """
    logger.info("=== INICIO DE LA FUNCIÓN CICLO_ROTACION_PATRON ===")
    
    # Validación inicial
    if df_turnos.empty:
        raise ValueError("El DataFrame de turnos está vacío.")
    
    if empleados <= 0:
        raise ValueError("El número de empleados debe ser mayor a 0.")
    
    # Determinar si el DataFrame tiene 'Turno' o 'Jornada'
    tiene_turno = 'Turno' in df_turnos.columns
    tiene_jornada = 'Jornada' in df_turnos.columns
    
    if not tiene_turno and not tiene_jornada:
        raise ValueError("El DataFrame debe tener una columna 'Turno' o 'Jornada'.")
    
    # Validar si es posible crear la secuencia
    cantidad_turnos = len(df_turnos)
    
    # Validar que haya al menos un turno
    if cantidad_turnos == 0:
        raise ValueError("Debe haber al menos un turno para crear la secuencia.")
    
    # Validar que la suma de cantidades de turnos sea exactamente igual al número de empleados
    suma_cantidades = df_turnos['Cantidad'].sum()
    if suma_cantidades != empleados:
        if suma_cantidades > empleados:
            raise ValueError(
                f"La suma de las cantidades de turnos ({suma_cantidades}) excede el número de empleados ({empleados}). "
                f"Reduzca las cantidades o aumente el número de empleados."
            )
        else:
            raise ValueError(
                f"Debe asignar todas las personas disponibles. Asignadas: {suma_cantidades}, Disponibles: {empleados}. "
                f"Aumente las cantidades para completar la asignación."
            )
    
    # Calcular longitud base de la secuencia
    longitud_secuencia_base = cantidad_turnos if empleados % cantidad_turnos == 0 else empleados
    duracion_por_turno = 1  # Siempre será 1 según los requisitos
    longitud_secuencia_final = longitud_secuencia_base * duracion_por_turno
    
    # Validar que la longitud de la secuencia no exceda el número de empleados
    if empleados > 1 and longitud_secuencia_final > empleados:
        raise ValueError(
            f"No es posible crear la secuencia. Necesitas mínimo {longitud_secuencia_final} "
            f"empleados pero solo tienes {empleados}. Reduzca la cantidad de turnos o aumente el número de empleados."
        )
    
    # Función auxiliar para mapear turno a jornada
    def mapear_turno_a_jornada(turno: str) -> str:
        """Mapea un turno a su jornada correspondiente."""
        # Si el DataFrame ya tenía jornadas, retornar la jornada directamente
        if tiene_jornada and not tiene_turno:
            return turno  # Ya es una jornada
        
        # Si tenemos turnos_info, buscar el mapeo
        if turnos_info and turno in turnos_info:
            jornada_raw = turnos_info[turno]
            return normalizar_jornada(jornada_raw)
        
        # Si el DataFrame tiene ambas columnas, buscar en el DataFrame
        if tiene_turno and tiene_jornada:
            fila = df_turnos[df_turnos['Turno'] == turno]
            if not fila.empty:
                jornada_raw = fila.iloc[0].get('Jornada', '')
                if jornada_raw:
                    return normalizar_jornada(jornada_raw)
        
        # Si no se encuentra mapeo, usar el turno como jornada (normalizado)
        return normalizar_jornada(turno)
    
    # ========== SECUENCIA 1: CON MAPEO AL COMIENZO (como estaba originalmente) ==========
    # Crear DataFrame con jornadas mapeadas al inicio
    if tiene_turno:
        # Mapear turnos a jornadas en el DataFrame
        df_jornadas = df_turnos.copy()
        df_jornadas['Jornada'] = df_jornadas['Turno'].apply(mapear_turno_a_jornada)
        # Agrupar por jornada y sumar cantidades, preservando el orden de aparición
        # Primero, crear un diccionario ordenado para preservar el orden
        jornadas_ordenadas = {}
        for _, row in df_jornadas.iterrows():
            jornada = row['Jornada']
            if jornada not in jornadas_ordenadas:
                jornadas_ordenadas[jornada] = 0
            jornadas_ordenadas[jornada] += row['Cantidad']
        
        # Crear DataFrame preservando el orden
        df_jornadas = pd.DataFrame([
            {'Jornada': jornada, 'Cantidad': cantidad}
            for jornada, cantidad in jornadas_ordenadas.items()
        ])
    else:
        # Si ya tiene jornadas, usar directamente
        df_jornadas = df_turnos.copy()
    
    # Calcular MCD para la secuencia con mapeo al comienzo
    mcd_1 = reduce(math.gcd, df_jornadas['Cantidad'].tolist())
    secuencia_madre_1 = []
    
    if mcd_1 > 1:
        cantidades_por_jornada = [n // mcd_1 for n in df_jornadas['Cantidad'].tolist()]
        df_jornadas_copy = df_jornadas.copy()
        df_jornadas_copy['Cantidad'] = cantidades_por_jornada
        
        for _, row in df_jornadas_copy.iterrows():
            jornada = row['Jornada']
            cantidad = row['Cantidad']
            secuencia_madre_1.extend([jornada] * cantidad)
    else:
        for _, row in df_jornadas.iterrows():
            jornada = row['Jornada']
            cantidad = row['Cantidad']
            secuencia_madre_1.extend([jornada] * cantidad)
    
    # Multiplicar cada elemento de la secuencia por la duración
    secuencia_final_1 = []
    for jornada in secuencia_madre_1:
        secuencia_final_1.extend([jornada] * duracion_por_turno)
    
    # ========== SECUENCIA 2: CON MAPEO AL FINAL (nueva implementación) ==========
    mcd_2 = reduce(math.gcd, df_turnos['Cantidad'].tolist())
    secuencia_madre_turnos = []  # Secuencia con turnos (antes del mapeo)
    
    if mcd_2 > 1:
        cantidades_por_turno = [n // mcd_2 for n in df_turnos['Cantidad'].tolist()]
        df_turnos_copy = df_turnos.copy()
        df_turnos_copy['Cantidad'] = cantidades_por_turno
        
        for _, row in df_turnos_copy.iterrows():
            # Trabajar con turnos durante el proceso
            if tiene_turno:
                turno = row.get('Turno', '')
            else:
                # Si solo tiene jornada, usar jornada como identificador temporal
                turno = row.get('Jornada', '')
            cantidad = row['Cantidad']
            secuencia_madre_turnos.extend([turno] * cantidad)
    else:
        for _, row in df_turnos.iterrows():
            # Trabajar con turnos durante el proceso
            if tiene_turno:
                turno = row.get('Turno', '')
            else:
                # Si solo tiene jornada, usar jornada como identificador temporal
                turno = row.get('Jornada', '')
            cantidad = row['Cantidad']
            secuencia_madre_turnos.extend([turno] * cantidad)
    
    longitud_secuencia = len(secuencia_madre_turnos)
    
    # Multiplicar cada elemento de la secuencia por la duración
    secuencia_final_turnos = []  # Secuencia con turnos (antes del mapeo)
    for turno in secuencia_madre_turnos:
        secuencia_final_turnos.extend([turno] * duracion_por_turno)
    
    # Mapear secuencia_madre de turnos a jornadas
    secuencia_madre_2 = [mapear_turno_a_jornada(turno) for turno in secuencia_madre_turnos]
    
    # Mapear secuencia_final de turnos a jornadas
    secuencia_final_2 = [mapear_turno_a_jornada(turno) for turno in secuencia_final_turnos]
    
    # Actualizar la longitud de la secuencia considerando la duración
    longitud_secuencia_final = longitud_secuencia * duracion_por_turno
    
    # Comparar secuencias: solo retornar la segunda si es diferente
    secuencia_alternativa = None
    secuencia_madre_alternativa = None
    
    if secuencia_final_1 != secuencia_final_2:
        secuencia_alternativa = secuencia_final_1
        secuencia_madre_alternativa = secuencia_madre_1
        logger.info(f"Secuencias diferentes detectadas. Secuencia alternativa (mapeo al comienzo): {secuencia_alternativa}")
    
    logger.info(f"Secuencia de rotación generada exitosamente (mapeo al final): {secuencia_final_2}")
    logger.info(f"Longitud de secuencia original: {longitud_secuencia}, con duración {duracion_por_turno}: {longitud_secuencia_final}")
    logger.info("===================================================\n")
    
    return longitud_secuencia_final, secuencia_final_2, secuencia_madre_2, secuencia_alternativa, secuencia_madre_alternativa

