from .generar_mallla_utils import seleccionador_equitativo, calcular_secuencia_madre, es_dia_especial, mapear_jornada_a_turnos, cargar_turnos_info
from .rotacion_utils import normalizar_jornada
from datetime import datetime, timedelta
import pandas as pd
from .models import AsignacionTurnoHistorica


def calcular_malla_turnos(
    escenario: int,
    lista_empleados_calcular: list,
    empleados_vac: list,
    empleados_inc: list,
    empleados_lic: list,
    fecha_inicio: str,
    fecha_fin: str,
    cargo: str,
    secuencia: list = None,
    multiplicador: int = 1,
    grupo: str = None,
    df_historico: pd.DataFrame = None,  # Histórico procesado (por semana) para seleccionador_equitativo
    df_historico_original: pd.DataFrame = None,  # Histórico original (por día) para concatenar
    dias_festivos: list = None,
    asignaciones_periodo_anterior: list = None,
    turnos: list = None,
    jornadas_iniciales_forzadas: dict = None,
    ultimo_dia_historico: dict = None  # Información del último día histórico {fecha: str, es_especial: bool}
):
    """
    Calcula la malla de turnos según el escenario determinado.
    
    Esta función procesa la asignación de turnos basándose en el escenario del período,
    que puede ser uno de los siguientes:
    1. De especial a regular: El último día histórico es especial y el primer día del nuevo período es regular
    2. De regular a regular: Ambos días son regulares
    3. De regular a especial: El último día histórico es regular y el primer día del nuevo período es especial
    4. De especial a especial: Ambos días son especiales
    
    Args:
        escenario (int): Número del escenario (1-4) o None si no hay histórico disponible
        lista_empleados_calcular (list): Lista de IDs de empleados a calcular turnos
        empleados_vac (list): Lista de empleados en vacaciones (con estructura {id, razon, etc.})
        empleados_inc (list): Lista de empleados en incapacidades (con estructura {id, razon, etc.})
        empleados_lic (list): Lista de empleados en licencias (con estructura {id, razon, etc.})
        fecha_inicio (str): Fecha de inicio del período en formato 'YYYY-MM-DD'
        fecha_fin (str): Fecha de fin del período en formato 'YYYY-MM-DD'
        cargo (str): Nombre del cargo o especialidad
        secuencia (list, optional): Lista de jornadas ordenadas que define el patrón de rotación. Defaults to None.
        multiplicador (int, optional): Multiplicador aplicado a la secuencia. Defaults to 1.
        grupo (str, optional): Nombre del grupo/cargo. Defaults to None.
        df_historico (pd.DataFrame, optional): DataFrame con el histórico procesado por semana. Defaults to None.
        dias_festivos (list, optional): Lista de fechas festivas en formato 'YYYY-MM-DD'. Defaults to None.
        asignaciones_periodo_anterior (list, optional): Lista de asignaciones del período anterior. Defaults to None.
        turnos (list, optional): Lista de diccionarios con 'turno', 'cantidad', 'jornada'. Defaults to None.
        jornadas_iniciales_forzadas (dict, optional): Diccionario que especifica jornadas forzadas para empleados.
            Estructura: {empleado_id: "jornada_deseada"} (ej: {123: "noche", 456: "tarde"}).
            Estos empleados iniciarán en posiciones que les asignen la jornada especificada en la primera semana.
            Defaults to None.
        ultimo_dia_historico (dict, optional): Información del último día histórico.
            Estructura: {'fecha': str, 'es_especial': bool}. Defaults to None.
    
    Returns:
        dict: Resultado del cálculo de la malla con información del escenario y posiciones asignadas
    
    Note:
        Cada escenario requiere una lógica diferente para el acoplamiento entre períodos.
        Esta función actúa como punto de entrada para la lógica específica de cada escenario.
    """
    print("\n" + "="*80)
    print("=== (calcular_malla_turnos) Inicio del cálculo de malla ===")
    print("="*80 + "\n")
    
    # Validar parámetros requeridos
    if not fecha_inicio or not fecha_fin:
        raise ValueError("fecha_inicio y fecha_fin son requeridos")
    
    if not cargo:
        raise ValueError("cargo es requerido")
    
    # Validar escenario
    if escenario is not None and escenario not in [1, 2, 3, 4]:
        raise ValueError(f"Escenario debe ser 1, 2, 3, 4 o None. Recibido: {escenario}")
    
    # Logging de parámetros recibidos
    print(f"--- (calcular_malla_turnos) Escenario: {escenario}")
    print(f"--- (calcular_malla_turnos) Cargo: {cargo}")
    print(f"--- (calcular_malla_turnos) Fecha inicio: {fecha_inicio}")
    print(f"--- (calcular_malla_turnos) Fecha fin: {fecha_fin}")
    print(f"--- (calcular_malla_turnos) Empleados a calcular: {len(lista_empleados_calcular)}")
    print(f"--- (calcular_malla_turnos) Empleados en vacaciones: {len(empleados_vac)}")
    print(f"--- (calcular_malla_turnos) Empleados en incapacidades: {len(empleados_inc)}")
    print(f"--- (calcular_malla_turnos) Empleados en licencias: {len(empleados_lic)}")
    print(f"--- (calcular_malla_turnos) Secuencia: {secuencia if secuencia else 'No proporcionada'}")
    print(f"--- (calcular_malla_turnos) Multiplicador: {multiplicador}")
    print(f"--- (calcular_malla_turnos) Grupo: {grupo if grupo else 'No proporcionado'}")
    print(f"--- (calcular_malla_turnos) Histórico disponible: {df_historico is not None and not df_historico.empty if df_historico is not None else False}")
    print(f"--- (calcular_malla_turnos) Días festivos: {len(dias_festivos) if dias_festivos else 0}")
    print(f"--- (calcular_malla_turnos) Asignaciones período anterior: {len(asignaciones_periodo_anterior) if asignaciones_periodo_anterior else 0}")
    
    # Inicializar resultado
    resultado = {
        'escenario': escenario,
        'empleados_procesados': len(lista_empleados_calcular),
        'empleados_vac': len(empleados_vac),
        'empleados_inc': len(empleados_inc),
        'empleados_lic': len(empleados_lic),
        'posiciones_equitativas': None
    }
    
    # Manejar caso cuando no hay escenario
    if escenario is None:
        print("--- (calcular_malla_turnos) ⚠️ No hay escenario disponible (sin histórico)")
        print("--- (calcular_malla_turnos) Se procesará sin acoplamiento con período anterior")
        # TODO: Implementar lógica para cuando no hay escenario
        pass
        resultado['escenario_descripcion'] = 'Sin histórico disponible'
        return resultado
    
    # Estructura condicional según el escenario
    escenarios_descripcion = {
        1: "De especial a regular",
        2: "De regular a regular",
        3: "De regular a especial",
        4: "De especial a especial"
    }
    
    resultado['escenario_descripcion'] = escenarios_descripcion.get(escenario, 'Desconocido')
    
    print(f"\n--- (calcular_malla_turnos) Procesando Escenario {escenario}: {escenarios_descripcion[escenario]}")
    print("="*80 + "\n")
    
    
    # ESCENARIO 1: De especial a regular
    if escenario == 1:
        print("--- (calcular_malla_turnos) ESCENARIO 1: De especial a regular")
        print("--- (calcular_malla_turnos) Lógica: El último día histórico es especial y el primer día del nuevo período es regular")
        
        try:
            # Usar información del último día histórico proporcionada como parámetro
            if not ultimo_dia_historico:
                print("--- (calcular_malla_turnos) ⚠️ ADVERTENCIA: No se pudo obtener información del último día histórico")
                print("--- (calcular_malla_turnos) Continuando sin forzar jornadas para empleados de día especial")
                jornadas_iniciales_forzadas_escenario1 = jornadas_iniciales_forzadas or {}
            else:
                fecha_ultimo_dia = ultimo_dia_historico.get('fecha')
                es_especial = ultimo_dia_historico.get('es_especial', False)
                
                print(f"--- (calcular_malla_turnos) Último día histórico: {fecha_ultimo_dia} (Especial: {es_especial})")
                
                # Verificar que realmente sea especial (debería serlo por el escenario)
                if es_especial:
                    # Identificar empleados con jornada "noche" en el día especial
                    print("\n--- (calcular_malla_turnos) Identificando empleados con jornada 'noche' en día especial...")
                    empleados_noche_dia_especial = obtener_empleados_jornada_dia_especial(
                        fecha_dia_especial=fecha_ultimo_dia,
                        cargo=cargo,
                        jornada_deseada="noche",
                        asignaciones_periodo_anterior=asignaciones_periodo_anterior,
                        grupo=grupo
                    )
                    
                    # Filtrar solo empleados que estén en lista_empleados_calcular
                    empleados_noche_validos = {}
                    lista_empleados_int = [int(emp) for emp in lista_empleados_calcular]
                    for emp_id, jornada in empleados_noche_dia_especial.items():
                        if emp_id in lista_empleados_int:
                            empleados_noche_validos[emp_id] = jornada
                    
                    print(f"--- (calcular_malla_turnos) Empleados con jornada 'noche' válidos (en lista_empleados_calcular): {len(empleados_noche_validos)}")
                    
                    # Combinar con jornadas_iniciales_forzadas existentes (si las hay)
                    if jornadas_iniciales_forzadas:
                        jornadas_iniciales_forzadas_escenario1 = {**jornadas_iniciales_forzadas, **empleados_noche_validos}
                        print(f"--- (calcular_malla_turnos) Combinando con jornadas forzadas existentes: {len(jornadas_iniciales_forzadas_escenario1)} total")
                    else:
                        jornadas_iniciales_forzadas_escenario1 = empleados_noche_validos
                else:
                    print("--- (calcular_malla_turnos) ⚠️ ADVERTENCIA: El último día histórico no es especial según la información obtenida")
                    jornadas_iniciales_forzadas_escenario1 = jornadas_iniciales_forzadas or {}
            
            # Continuar con la lógica similar a escenarios 3 y 4
            # Validaciones iniciales
            if not lista_empleados_calcular:
                print("--- (calcular_malla_turnos) ⚠️ ERROR: lista_empleados_calcular está vacía")
                resultado['error'] = 'No hay empleados para calcular'
                return resultado
            
            if not secuencia:
                print("--- (calcular_malla_turnos) ⚠️ ERROR: secuencia no proporcionada o está vacía")
                resultado['error'] = 'Secuencia no proporcionada'
                return resultado
            
            if df_historico is None or df_historico.empty:
                print("--- (calcular_malla_turnos) ⚠️ ADVERTENCIA: df_historico no disponible o está vacío")
                print("--- (calcular_malla_turnos) El seleccionador_equitativo requiere histórico para funcionar correctamente")
            
            print("--- (calcular_malla_turnos) Validaciones completadas:")
            print(f"--- (calcular_malla_turnos)   - Empleados a calcular: {len(lista_empleados_calcular)}")
            print(f"--- (calcular_malla_turnos)   - Longitud de secuencia: {len(secuencia)}")
            print(f"--- (calcular_malla_turnos)   - Histórico disponible: {df_historico is not None and not df_historico.empty if df_historico is not None else False}")
            print(f"--- (calcular_malla_turnos)   - Jornadas iniciales forzadas: {len(jornadas_iniciales_forzadas_escenario1) if jornadas_iniciales_forzadas_escenario1 else 0}")
            
            # Calcular secuencia madre (encuentra la frecuencia más corta eliminando duplicados consecutivos)
            print("\n--- (calcular_malla_turnos) Calculando secuencia madre...")
            secuencia_madre = calcular_secuencia_madre(secuencia, multiplicador)
            print(f"--- (calcular_malla_turnos) Secuencia madre calculada: {secuencia_madre}")
            print(f"--- (calcular_malla_turnos) Longitud secuencia madre: {len(secuencia_madre)}")
            
            # Extender secuencia si es menor que la cantidad de empleados
            cantidad_empleados = len(lista_empleados_calcular)
            if len(secuencia) < cantidad_empleados:
                print(f"\n--- (calcular_malla_turnos) Extendiendo secuencia: {len(secuencia)} < {cantidad_empleados}")
                print(f"--- (calcular_malla_turnos) Secuencia original: {secuencia}")
                
                veces_repetir = cantidad_empleados // len(secuencia)
                elementos_adicionales = cantidad_empleados % len(secuencia)
                
                secuencia_extendida = secuencia * veces_repetir
                if elementos_adicionales > 0:
                    secuencia_extendida.extend(secuencia[:elementos_adicionales])
                
                secuencia = secuencia_extendida
                print(f"--- (calcular_malla_turnos) Secuencia extendida: {secuencia}")
                print(f"--- (calcular_malla_turnos) Nueva longitud: {len(secuencia)}")
            else:
                print(f"\n--- (calcular_malla_turnos) No es necesario extender secuencia: {len(secuencia)} >= {cantidad_empleados}")
            
            # Llamar a seleccionador_equitativo
            print("\n--- (calcular_malla_turnos) Llamando a seleccionador_equitativo...")
            print("--- (calcular_malla_turnos) Parámetros:")
            print(f"--- (calcular_malla_turnos)   - list_empleados: {len(lista_empleados_calcular)} empleados")
            print(f"--- (calcular_malla_turnos)   - secuencia_jornadas: {len(secuencia)} elementos")
            print(f"--- (calcular_malla_turnos)   - secuencia_madre_jornadas: {len(secuencia_madre)} elementos")
            print(f"--- (calcular_malla_turnos)   - grupo: {grupo if grupo else 'None'}")
            
            # Asegurar que df_historico tenga el formato correcto (procesado por semana)
            if df_historico is None or df_historico.empty:
                df_historico_para_seleccionador = pd.DataFrame(columns=['Empleado', 'NombreEmpleado', 'Cargo'])
                print("--- (calcular_malla_turnos) ⚠️ df_historico está vacío o None, usando DataFrame vacío con columnas esperadas")
            else:
                columnas_esperadas = ['Empleado', 'NombreEmpleado', 'Cargo']
                if all(col in df_historico.columns for col in columnas_esperadas):
                    df_historico_para_seleccionador = df_historico
                    print("--- (calcular_malla_turnos) ✅ df_historico tiene el formato correcto (procesado por semana)")
                else:
                    df_historico_para_seleccionador = pd.DataFrame(columns=columnas_esperadas)
                    print(f"--- (calcular_malla_turnos) ⚠️ df_historico no tiene el formato esperado. Columnas: {list(df_historico.columns)}")
                    print("--- (calcular_malla_turnos) Usando DataFrame vacío con columnas esperadas")
            
            posiciones_equitativas = seleccionador_equitativo(
                list_empleados=lista_empleados_calcular,
                list_secuencia_extendida=secuencia,
                df_historico=df_historico_para_seleccionador,
                dict_restricciones=None,
                dict_jornadas_iniciales_forzadas=jornadas_iniciales_forzadas_escenario1
            )
            
            print("\n--- (calcular_malla_turnos) ✅ seleccionador_equitativo completado exitosamente")
            print(f"--- (calcular_malla_turnos) Posiciones asignadas: {len(posiciones_equitativas)} empleados")
            print(f"--- (calcular_malla_turnos) Posiciones: {posiciones_equitativas}")
            
            # Generar malla desde posiciones
            if turnos:
                print("\n--- (calcular_malla_turnos) Generando malla desde posiciones equitativas...")
                try:
                    df_malla = generar_malla_desde_posiciones(
                        posiciones_equitativas=posiciones_equitativas,
                        secuencia=secuencia,
                        lista_empleados_calcular=lista_empleados_calcular,
                        fecha_inicio=fecha_inicio,
                        fecha_fin=fecha_fin,
                        turnos=turnos,
                        grupo=grupo,
                        dias_festivos=dias_festivos,
                        df_historico=df_historico_original  # Pasar histórico original para concatenar
                    )
                    
                    print(f"\n--- (calcular_malla_turnos) ✅ Malla generada exitosamente: {len(df_malla)} asignaciones")
                    resultado['df_malla'] = df_malla
                    resultado['total_asignaciones'] = len(df_malla)
                except Exception as e:
                    print(f"--- (calcular_malla_turnos) ❌ ERROR al generar malla: {str(e)}")
                    import traceback
                    print(f"--- (calcular_malla_turnos) Traceback: {traceback.format_exc()}")
                    resultado['error_malla'] = str(e)
            else:
                print("--- (calcular_malla_turnos) ⚠️ ADVERTENCIA: turnos no proporcionado, no se puede generar malla")
            
            # Almacenar resultado
            resultado['posiciones_equitativas'] = posiciones_equitativas
            resultado['secuencia_madre'] = secuencia_madre
            resultado['success'] = True
            
        except Exception as e:
            print(f"--- (calcular_malla_turnos) ❌ ERROR en escenario 1: {str(e)}")
            import traceback
            print(f"--- (calcular_malla_turnos) Traceback: {traceback.format_exc()}")
            resultado['error'] = str(e)
            resultado['success'] = False
    
    # ESCENARIO 2: De regular a regular
    elif escenario == 2:
        print("--- (calcular_malla_turnos) ESCENARIO 2: De regular a regular")
        print("--- (calcular_malla_turnos) Lógica: Ambos días (histórico y nuevo) son regulares")
        print("--- (calcular_malla_turnos) Completar primera semana con último turno y aplicar lógica del escenario 4")
        
        try:
            # PASO 1: Identificar último turno de cada empleado y completar primera semana
            print("\n--- (calcular_malla_turnos) PASO 1: Identificando último turno de cada empleado...")
            
            # Obtener días regulares de la primera semana
            fecha_inicio_dt = datetime.strptime(fecha_inicio, '%Y-%m-%d')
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
            print(f"--- (calcular_malla_turnos) Días regulares de la primera semana: {dias_primera_semana}")
            
            # Obtener último turno de cada empleado y crear asignaciones
            asignaciones_primera_semana = []
            empleados_sin_historico = []
            
            for empleado_id in lista_empleados_calcular:
                empleado_id_int = int(empleado_id)
                
                # Buscar último turno en asignaciones_periodo_anterior (prioridad)
                ultimo_turno = None
                ultima_fecha = None
                
                if asignaciones_periodo_anterior:
                    asignaciones_empleado = [
                        a for a in asignaciones_periodo_anterior
                        if (a.get('empleado_id') == empleado_id_int or 
                            str(a.get('empleado_id')) == str(empleado_id_int))
                        and a.get('turno') and a.get('turno') != 'DES'
                    ]
                    
                    if asignaciones_empleado:
                        # Ordenar por fecha descendente
                        asignaciones_empleado_ordenadas = sorted(
                            asignaciones_empleado,
                            key=lambda x: pd.to_datetime(x.get('fecha', '1900-01-01')),
                            reverse=True
                        )
                        ultima_asignacion = asignaciones_empleado_ordenadas[0]
                        ultimo_turno = ultima_asignacion.get('turno')
                        ultima_fecha = ultima_asignacion.get('fecha')
                
                # Si no se encontró en asignaciones_periodo_anterior, buscar en df_historico_original
                if not ultimo_turno and df_historico_original is not None and not df_historico_original.empty:
                    # Verificar que tenga las columnas necesarias
                    if 'empleado_id' in df_historico_original.columns or 'Empleado' in df_historico_original.columns:
                        col_empleado = 'empleado_id' if 'empleado_id' in df_historico_original.columns else 'Empleado'
                        col_fecha = 'fecha' if 'fecha' in df_historico_original.columns else 'Día'
                        col_turno = 'turno' if 'turno' in df_historico_original.columns else 'Turno'
                        
                        df_empleado = df_historico_original[
                            (df_historico_original[col_empleado] == empleado_id_int) |
                            (df_historico_original[col_empleado].astype(str) == str(empleado_id_int))
                        ].copy()
                        
                        if not df_empleado.empty:
                            # Filtrar turnos válidos (no DES)
                            df_empleado = df_empleado[
                                (df_empleado[col_turno].notna()) &
                                (df_empleado[col_turno].astype(str) != 'DES')
                            ]
                            
                            if not df_empleado.empty:
                                # Ordenar por fecha descendente
                                df_empleado[col_fecha] = pd.to_datetime(df_empleado[col_fecha])
                                df_empleado = df_empleado.sort_values(col_fecha, ascending=False)
                                ultima_fila = df_empleado.iloc[0]
                                ultimo_turno = str(ultima_fila[col_turno])
                                ultima_fecha = ultima_fila[col_fecha].strftime('%Y-%m-%d')
                
                # Si se encontró último turno, crear asignaciones para la primera semana
                if ultimo_turno:
                    print(f"--- (calcular_malla_turnos) Empleado {empleado_id_int}: último turno '{ultimo_turno}' (fecha: {ultima_fecha})")
                    for fecha_str in dias_primera_semana:
                        asignaciones_primera_semana.append({
                            'Día': fecha_str,
                            'Turno': ultimo_turno,
                            'Empleado': empleado_id_int
                        })
                else:
                    empleados_sin_historico.append(empleado_id_int)
                    print(f"--- (calcular_malla_turnos) ⚠️ Empleado {empleado_id_int}: No se encontró último turno histórico")
            
            print(f"\n--- (calcular_malla_turnos) ✅ Asignaciones de primera semana creadas: {len(asignaciones_primera_semana)}")
            if empleados_sin_historico:
                print(f"--- (calcular_malla_turnos) ⚠️ Empleados sin histórico (se saltarán en primera semana): {len(empleados_sin_historico)}")
            
            # PASO 2: Concatenar asignaciones de primera semana al histórico original
            print("\n--- (calcular_malla_turnos) PASO 2: Concatenando asignaciones de primera semana al histórico...")
            
            if asignaciones_primera_semana:
                df_asignaciones_semana = pd.DataFrame(asignaciones_primera_semana)
                
                # Normalizar columnas del histórico original si es necesario
                if df_historico_original is not None and not df_historico_original.empty:
                    # Verificar y normalizar columnas
                    if 'fecha' in df_historico_original.columns:
                        df_historico_original_normalizado = df_historico_original.copy()
                        df_historico_original_normalizado['Día'] = pd.to_datetime(df_historico_original_normalizado['fecha']).dt.strftime('%Y-%m-%d')
                        if 'turno' in df_historico_original_normalizado.columns:
                            df_historico_original_normalizado['Turno'] = df_historico_original_normalizado['turno']
                        if 'empleado_id' in df_historico_original_normalizado.columns:
                            df_historico_original_normalizado['Empleado'] = df_historico_original_normalizado['empleado_id']
                        
                        # Seleccionar solo las columnas necesarias
                        columnas_necesarias = ['Día', 'Turno', 'Empleado']
                        columnas_disponibles = [col for col in columnas_necesarias if col in df_historico_original_normalizado.columns]
                        df_historico_original_normalizado = df_historico_original_normalizado[columnas_disponibles]
                    else:
                        # Ya tiene el formato correcto
                        df_historico_original_normalizado = df_historico_original[['Día', 'Turno', 'Empleado']].copy()
                    
                    # Concatenar
                    df_historico_original_actualizado = pd.concat(
                        [df_historico_original_normalizado, df_asignaciones_semana],
                        ignore_index=True
                    )
                    print(f"--- (calcular_malla_turnos) ✅ Histórico actualizado: {len(df_historico_original_normalizado)} registros originales + {len(df_asignaciones_semana)} nuevos = {len(df_historico_original_actualizado)} total")
                else:
                    # No hay histórico original, usar solo las asignaciones de la primera semana
                    df_historico_original_actualizado = df_asignaciones_semana
                    print(f"--- (calcular_malla_turnos) ✅ Histórico creado con asignaciones de primera semana: {len(df_historico_original_actualizado)} registros")
            else:
                # No hay asignaciones de primera semana, usar histórico original tal cual
                df_historico_original_actualizado = df_historico_original
                print("--- (calcular_malla_turnos) ⚠️ No hay asignaciones de primera semana para concatenar")
            
            # PASO 3: Aplicar lógica del escenario 4
            print("\n--- (calcular_malla_turnos) PASO 3: Aplicando lógica del seleccionador_equitativo...")
            
            # Validaciones iniciales
            if not lista_empleados_calcular:
                print("--- (calcular_malla_turnos) ⚠️ ERROR: lista_empleados_calcular está vacía")
                resultado['error'] = 'No hay empleados para calcular'
                return resultado
            
            if not secuencia:
                print("--- (calcular_malla_turnos) ⚠️ ERROR: secuencia no proporcionada o está vacía")
                resultado['error'] = 'Secuencia no proporcionada'
                return resultado
            
            if df_historico is None or df_historico.empty:
                print("--- (calcular_malla_turnos) ⚠️ ADVERTENCIA: df_historico no disponible o está vacío")
                print("--- (calcular_malla_turnos) El seleccionador_equitativo requiere histórico para funcionar correctamente")
            
            print("--- (calcular_malla_turnos) Validaciones completadas:")
            print(f"--- (calcular_malla_turnos)   - Empleados a calcular: {len(lista_empleados_calcular)}")
            print(f"--- (calcular_malla_turnos)   - Longitud de secuencia: {len(secuencia)}")
            print(f"--- (calcular_malla_turnos)   - Histórico disponible: {df_historico is not None and not df_historico.empty if df_historico is not None else False}")
            
            # Calcular secuencia madre (encuentra la frecuencia más corta eliminando duplicados consecutivos)
            print("\n--- (calcular_malla_turnos) Calculando secuencia madre...")
            secuencia_madre = calcular_secuencia_madre(secuencia, multiplicador)
            print(f"--- (calcular_malla_turnos) Secuencia madre calculada: {secuencia_madre}")
            print(f"--- (calcular_malla_turnos) Longitud secuencia madre: {len(secuencia_madre)}")
            
            # Extender secuencia si es menor que la cantidad de empleados
            cantidad_empleados = len(lista_empleados_calcular)
            if len(secuencia) < cantidad_empleados:
                print(f"\n--- (calcular_malla_turnos) Extendiendo secuencia: {len(secuencia)} < {cantidad_empleados}")
                print(f"--- (calcular_malla_turnos) Secuencia original: {secuencia}")
                
                # Calcular cuántas veces repetir la secuencia completa
                veces_repetir = cantidad_empleados // len(secuencia)
                elementos_adicionales = cantidad_empleados % len(secuencia)
                
                # Repetir la secuencia completa
                secuencia_extendida = secuencia * veces_repetir
                
                # Agregar elementos adicionales si es necesario
                if elementos_adicionales > 0:
                    secuencia_extendida.extend(secuencia[:elementos_adicionales])
                
                secuencia = secuencia_extendida
                print(f"--- (calcular_malla_turnos) Secuencia extendida: {secuencia}")
                print(f"--- (calcular_malla_turnos) Nueva longitud: {len(secuencia)}")
            else:
                print(f"\n--- (calcular_malla_turnos) No es necesario extender secuencia: {len(secuencia)} >= {cantidad_empleados}")
            
            # Llamar a seleccionador_equitativo
            print("\n--- (calcular_malla_turnos) Llamando a seleccionador_equitativo...")
            print("--- (calcular_malla_turnos) Parámetros:")
            print(f"--- (calcular_malla_turnos)   - list_empleados: {len(lista_empleados_calcular)} empleados")
            print(f"--- (calcular_malla_turnos)   - secuencia_jornadas: {len(secuencia)} elementos")
            print(f"--- (calcular_malla_turnos)   - secuencia_madre_jornadas: {len(secuencia_madre)} elementos")
            print(f"--- (calcular_malla_turnos)   - grupo: {grupo if grupo else 'None'}")
            
            # Asegurar que df_historico tenga el formato correcto (procesado por semana)
            if df_historico is None or df_historico.empty:
                df_historico_para_seleccionador = pd.DataFrame(columns=['Empleado', 'NombreEmpleado', 'Cargo'])
                print("--- (calcular_malla_turnos) ⚠️ df_historico está vacío o None, usando DataFrame vacío con columnas esperadas")
            else:
                # Verificar que tenga las columnas esperadas del formato procesado
                columnas_esperadas = ['Empleado', 'NombreEmpleado', 'Cargo']
                if all(col in df_historico.columns for col in columnas_esperadas):
                    df_historico_para_seleccionador = df_historico
                    print("--- (calcular_malla_turnos) ✅ df_historico tiene el formato correcto (procesado por semana)")
                else:
                    # Si no tiene el formato correcto, crear DataFrame vacío
                    df_historico_para_seleccionador = pd.DataFrame(columns=columnas_esperadas)
                    print(f"--- (calcular_malla_turnos) ⚠️ df_historico no tiene el formato esperado. Columnas: {list(df_historico.columns)}")
                    print("--- (calcular_malla_turnos) Usando DataFrame vacío con columnas esperadas")
            
            posiciones_equitativas = seleccionador_equitativo(
                list_empleados=lista_empleados_calcular,
                list_secuencia_extendida=secuencia,
                df_historico=df_historico_para_seleccionador,
                dict_restricciones=None,
                dict_jornadas_iniciales_forzadas=jornadas_iniciales_forzadas
            )
            
            print("\n--- (calcular_malla_turnos) ✅ seleccionador_equitativo completado exitosamente")
            print(f"--- (calcular_malla_turnos) Posiciones asignadas: {len(posiciones_equitativas)} empleados")
            print(f"--- (calcular_malla_turnos) Posiciones: {posiciones_equitativas}")
            
            # Generar malla desde posiciones
            if turnos:
                print("\n--- (calcular_malla_turnos) Generando malla desde posiciones equitativas...")
                try:
                    # Calcular fecha de inicio para la generación (después de la primera semana)
                    fecha_inicio_dt = datetime.strptime(fecha_inicio, '%Y-%m-%d')
                    fecha_fin_dt = datetime.strptime(fecha_fin, '%Y-%m-%d')
                    lunes_semana = fecha_inicio_dt - timedelta(days=fecha_inicio_dt.weekday())
                    domingo_semana = lunes_semana + timedelta(days=6)
                    fecha_inicio_despues_semana = (domingo_semana + timedelta(days=1)).strftime('%Y-%m-%d')
                    fecha_inicio_despues_semana_dt = datetime.strptime(fecha_inicio_despues_semana, '%Y-%m-%d')
                    
                    print(f"--- (calcular_malla_turnos) Primera semana completada: {fecha_inicio} - {domingo_semana.strftime('%Y-%m-%d')}")
                    print(f"--- (calcular_malla_turnos) Generando malla desde: {fecha_inicio_despues_semana}")
                    
                    # VALIDACIÓN: Verificar si hay días adicionales después de la primera semana
                    # También verificar si el período termina en día especial y necesita días regulares de la semana siguiente
                    fecha_fin_es_especial = es_dia_especial(fecha_fin, dias_festivos) if dias_festivos else False
                    dia_siguiente_fecha_fin = (fecha_fin_dt + timedelta(days=1)).strftime('%Y-%m-%d')
                    dia_siguiente_es_regular = not es_dia_especial(dia_siguiente_fecha_fin, dias_festivos) if dias_festivos else True
                    
                    # Si el período termina en día especial y el día siguiente es regular, necesitamos generar la semana siguiente
                    necesita_semana_siguiente = fecha_fin_es_especial and dia_siguiente_es_regular
                    
                    if fecha_inicio_despues_semana_dt > fecha_fin_dt and not necesita_semana_siguiente:
                        print(f"--- (calcular_malla_turnos) ℹ️ La primera semana completa ya cubre todo el período")
                        print(f"--- (calcular_malla_turnos) ℹ️ No hay días adicionales después de la primera semana para generar (fecha_inicio_despues_semana={fecha_inicio_despues_semana} > fecha_fin={fecha_fin})")
                        
                        # Filtrar asignaciones de primera semana para incluir solo las del período
                        if asignaciones_primera_semana:
                            df_asignaciones_periodo = pd.DataFrame(asignaciones_primera_semana)
                            # Filtrar por fecha: solo las que están dentro del período
                            df_asignaciones_periodo['Día_dt'] = pd.to_datetime(df_asignaciones_periodo['Día'])
                            df_asignaciones_periodo = df_asignaciones_periodo[
                                (df_asignaciones_periodo['Día_dt'] >= fecha_inicio_dt) &
                                (df_asignaciones_periodo['Día_dt'] <= fecha_fin_dt)
                            ].copy()
                            df_asignaciones_periodo = df_asignaciones_periodo.drop(columns=['Día_dt'])
                            
                            print(f"--- (calcular_malla_turnos) ✅ Asignaciones del período filtradas: {len(df_asignaciones_periodo)} de {len(asignaciones_primera_semana)} asignaciones de primera semana")
                            
                            # IMPORTANTE: Concatenar con el histórico original (antes de agregar la primera semana)
                            # para incluir todo el histórico en el resultado final
                            if df_historico_original is not None and not df_historico_original.empty:
                                print(f"--- (calcular_malla_turnos) Concatenando histórico original con asignaciones del período...")
                                
                                # Normalizar columnas del histórico original si es necesario
                                df_historico_normalizado = df_historico_original.copy()
                                
                                # Mapear columnas del histórico a formato estándar
                                columnas_mapeo = {}
                                if 'fecha' in df_historico_normalizado.columns and 'Día' not in df_historico_normalizado.columns:
                                    columnas_mapeo['fecha'] = 'Día'
                                if 'turno' in df_historico_normalizado.columns and 'Turno' not in df_historico_normalizado.columns:
                                    columnas_mapeo['turno'] = 'Turno'
                                if 'empleado_id' in df_historico_normalizado.columns and 'Empleado' not in df_historico_normalizado.columns:
                                    columnas_mapeo['empleado_id'] = 'Empleado'
                                
                                if columnas_mapeo:
                                    df_historico_normalizado = df_historico_normalizado.rename(columns=columnas_mapeo)
                                
                                # Verificar que tenga las columnas necesarias
                                columnas_requeridas = ['Día', 'Turno', 'Empleado']
                                columnas_faltantes = [col for col in columnas_requeridas if col not in df_historico_normalizado.columns]
                                
                                if not columnas_faltantes:
                                    # Convertir Día a string si es datetime
                                    if pd.api.types.is_datetime64_any_dtype(df_historico_normalizado['Día']):
                                        df_historico_normalizado['Día'] = df_historico_normalizado['Día'].dt.strftime('%Y-%m-%d')
                                    
                                    # Convertir Empleado a int si es necesario
                                    if 'Empleado' in df_historico_normalizado.columns:
                                        df_historico_normalizado['Empleado'] = df_historico_normalizado['Empleado'].astype(int)
                                    
                                    # Filtrar histórico para excluir fechas que ya están en asignaciones_periodo
                                    # (para evitar duplicados con la primera semana que ya se agregó al histórico)
                                    fechas_periodo = set(df_asignaciones_periodo['Día'].astype(str).unique())
                                    df_historico_normalizado['Día_str'] = df_historico_normalizado['Día'].astype(str)
                                    df_historico_sin_duplicados = df_historico_normalizado[
                                        ~df_historico_normalizado['Día_str'].isin(fechas_periodo)
                                    ].copy()
                                    df_historico_sin_duplicados = df_historico_sin_duplicados.drop(columns=['Día_str'])
                                    
                                    # Concatenar histórico con asignaciones del período
                                    df_malla_completa = pd.concat([df_historico_sin_duplicados, df_asignaciones_periodo], ignore_index=True)
                                    
                                    # Eliminar duplicados (mantener las nuevas sobre las históricas)
                                    antes_duplicados = len(df_malla_completa)
                                    df_malla_completa = df_malla_completa.drop_duplicates(subset=['Día', 'Empleado'], keep='last')
                                    duplicados_eliminados = antes_duplicados - len(df_malla_completa)
                                    
                                    if duplicados_eliminados > 0:
                                        print(f"--- (calcular_malla_turnos) Duplicados eliminados: {duplicados_eliminados}")
                                    
                                    # Ordenar por fecha y empleado
                                    df_malla_completa = df_malla_completa.sort_values(['Día', 'Empleado']).reset_index(drop=True)
                                    
                                    print(f"--- (calcular_malla_turnos) ✅ Malla completa (histórico + período): {len(df_historico_sin_duplicados)} histórico + {len(df_asignaciones_periodo)} período = {len(df_malla_completa)} total")
                                    
                                    resultado['df_malla'] = df_malla_completa
                                    resultado['total_asignaciones'] = len(df_malla_completa)
                                else:
                                    print(f"--- (calcular_malla_turnos) ⚠️ ADVERTENCIA: El histórico no tiene las columnas requeridas: {columnas_faltantes}")
                                    resultado['df_malla'] = df_asignaciones_periodo
                                    resultado['total_asignaciones'] = len(df_asignaciones_periodo)
                            else:
                                # No hay histórico, usar solo asignaciones del período
                                resultado['df_malla'] = df_asignaciones_periodo
                                resultado['total_asignaciones'] = len(df_asignaciones_periodo)
                        else:
                            # No hay asignaciones de primera semana
                            # Si hay histórico, retornarlo; si no, retornar DataFrame vacío
                            if df_historico_original is not None and not df_historico_original.empty:
                                print(f"--- (calcular_malla_turnos) No hay asignaciones de primera semana, retornando solo histórico")
                                # Normalizar histórico como en el caso anterior
                                df_historico_normalizado = df_historico_original.copy()
                                columnas_mapeo = {}
                                if 'fecha' in df_historico_normalizado.columns and 'Día' not in df_historico_normalizado.columns:
                                    columnas_mapeo['fecha'] = 'Día'
                                if 'turno' in df_historico_normalizado.columns and 'Turno' not in df_historico_normalizado.columns:
                                    columnas_mapeo['turno'] = 'Turno'
                                if 'empleado_id' in df_historico_normalizado.columns and 'Empleado' not in df_historico_normalizado.columns:
                                    columnas_mapeo['empleado_id'] = 'Empleado'
                                
                                if columnas_mapeo:
                                    df_historico_normalizado = df_historico_normalizado.rename(columns=columnas_mapeo)
                                
                                columnas_requeridas = ['Día', 'Turno', 'Empleado']
                                if all(col in df_historico_normalizado.columns for col in columnas_requeridas):
                                    if pd.api.types.is_datetime64_any_dtype(df_historico_normalizado['Día']):
                                        df_historico_normalizado['Día'] = df_historico_normalizado['Día'].dt.strftime('%Y-%m-%d')
                                    if 'Empleado' in df_historico_normalizado.columns:
                                        df_historico_normalizado['Empleado'] = df_historico_normalizado['Empleado'].astype(int)
                                    
                                    resultado['df_malla'] = df_historico_normalizado
                                    resultado['total_asignaciones'] = len(df_historico_normalizado)
                                else:
                                    df_malla = pd.DataFrame(columns=['Día', 'Turno', 'Empleado'])
                                    resultado['df_malla'] = df_malla
                                    resultado['total_asignaciones'] = 0
                            else:
                                df_malla = pd.DataFrame(columns=['Día', 'Turno', 'Empleado'])
                                resultado['df_malla'] = df_malla
                                resultado['total_asignaciones'] = 0
                                print(f"--- (calcular_malla_turnos) ✅ Malla generada exitosamente: 0 asignaciones (sin primera semana ni histórico)")
                    elif necesita_semana_siguiente:
                        # El período termina en día especial y el día siguiente es regular
                        # Necesitamos generar los días regulares de la semana siguiente para validar el día especial
                        print(f"--- (calcular_malla_turnos) ⚠️ El período termina en día especial ({fecha_fin}) y el día siguiente es regular ({dia_siguiente_fecha_fin})")
                        print(f"--- (calcular_malla_turnos) ℹ️ Generando días regulares de la semana siguiente para validar el día especial...")
                        
                        # Calcular fecha_fin_extendida hasta el domingo de la semana siguiente
                        lunes_semana_siguiente = fecha_inicio_despues_semana_dt
                        domingo_semana_siguiente = lunes_semana_siguiente + timedelta(days=6)
                        fecha_fin_extendida = domingo_semana_siguiente.strftime('%Y-%m-%d')
                        
                        print(f"--- (calcular_malla_turnos) Generando desde {fecha_inicio_despues_semana} hasta {fecha_fin_extendida} (extendido para validación)")
                        
                        # Generar malla extendida
                        df_malla_extendida = generar_malla_desde_posiciones(
                            posiciones_equitativas=posiciones_equitativas,
                            secuencia=secuencia,
                            lista_empleados_calcular=lista_empleados_calcular,
                            fecha_inicio=fecha_inicio_despues_semana,
                            fecha_fin=fecha_fin_extendida,
                            turnos=turnos,
                            grupo=grupo,
                            dias_festivos=dias_festivos,
                            df_historico=df_historico_original_actualizado
                        )
                        
                        # Combinar asignaciones de primera semana (solo las del período) con las generadas
                        if asignaciones_primera_semana:
                            df_asignaciones_semana = pd.DataFrame(asignaciones_primera_semana)
                            # Filtrar por fecha: solo las que están dentro del período
                            df_asignaciones_semana['Día_dt'] = pd.to_datetime(df_asignaciones_semana['Día'])
                            df_asignaciones_semana = df_asignaciones_semana[
                                (df_asignaciones_semana['Día_dt'] >= fecha_inicio_dt) &
                                (df_asignaciones_semana['Día_dt'] <= fecha_fin_dt)
                            ].copy()
                            df_asignaciones_semana = df_asignaciones_semana.drop(columns=['Día_dt'])
                            
                            # Combinar con las asignaciones generadas
                            if not df_malla_extendida.empty:
                                df_malla = pd.concat([df_asignaciones_semana, df_malla_extendida], ignore_index=True)
                                print(f"--- (calcular_malla_turnos) ✅ Asignaciones combinadas: {len(df_asignaciones_semana)} de primera semana + {len(df_malla_extendida)} generadas = {len(df_malla)} total")
                            else:
                                df_malla = df_asignaciones_semana
                                print(f"--- (calcular_malla_turnos) ✅ Solo asignaciones de primera semana: {len(df_malla)} asignaciones")
                        else:
                            df_malla = df_malla_extendida
                            print(f"--- (calcular_malla_turnos) ✅ Solo asignaciones generadas: {len(df_malla)} asignaciones")
                        
                        # NO filtrar aquí: views.py necesita los días fuera del período para preparar asignaciones_futuras_regulares
                        # El filtrado se hará en views.py después de preparar asignaciones_futuras_regulares
                        print(f"--- (calcular_malla_turnos) ℹ️ df_malla incluye días fuera del período (hasta {fecha_fin_extendida}) para validación de días especiales")
                        print(f"--- (calcular_malla_turnos) ℹ️ El filtrado se hará en views.py después de preparar asignaciones_futuras_regulares")
                        
                        print(f"\n--- (calcular_malla_turnos) ✅ Malla generada exitosamente: {len(df_malla)} asignaciones (incluye días fuera del período para validación)")
                        resultado['df_malla'] = df_malla
                        resultado['total_asignaciones'] = len(df_malla)
                    else:
                        # Proceder con la generación normal
                        df_malla = generar_malla_desde_posiciones(
                            posiciones_equitativas=posiciones_equitativas,
                            secuencia=secuencia,
                            lista_empleados_calcular=lista_empleados_calcular,
                            fecha_inicio=fecha_inicio_despues_semana,  # Empezar después de la primera semana
                            fecha_fin=fecha_fin,
                            turnos=turnos,
                            grupo=grupo,
                            dias_festivos=dias_festivos,
                            df_historico=df_historico_original_actualizado  # Pasar histórico actualizado (con primera semana)
                        )
                        
                        # Combinar asignaciones de primera semana (solo las del período) con las generadas
                        if asignaciones_primera_semana:
                            df_asignaciones_semana = pd.DataFrame(asignaciones_primera_semana)
                            # Filtrar por fecha: solo las que están dentro del período
                            df_asignaciones_semana['Día_dt'] = pd.to_datetime(df_asignaciones_semana['Día'])
                            df_asignaciones_semana = df_asignaciones_semana[
                                (df_asignaciones_semana['Día_dt'] >= fecha_inicio_dt) &
                                (df_asignaciones_semana['Día_dt'] <= fecha_fin_dt)
                            ].copy()
                            df_asignaciones_semana = df_asignaciones_semana.drop(columns=['Día_dt'])
                            
                            # Combinar con las asignaciones generadas
                            if not df_malla.empty:
                                df_malla = pd.concat([df_asignaciones_semana, df_malla], ignore_index=True)
                                print(f"--- (calcular_malla_turnos) ✅ Asignaciones combinadas: {len(df_asignaciones_semana)} de primera semana + {len(df_malla) - len(df_asignaciones_semana)} generadas = {len(df_malla)} total")
                            else:
                                df_malla = df_asignaciones_semana
                                print(f"--- (calcular_malla_turnos) ✅ Solo asignaciones de primera semana: {len(df_malla)} asignaciones")
                        
                        print(f"\n--- (calcular_malla_turnos) ✅ Malla generada exitosamente: {len(df_malla)} asignaciones")
                        resultado['df_malla'] = df_malla
                        resultado['total_asignaciones'] = len(df_malla)
                except Exception as e:
                    print(f"--- (calcular_malla_turnos) ❌ ERROR al generar malla: {str(e)}")
                    import traceback
                    print(f"--- (calcular_malla_turnos) Traceback: {traceback.format_exc()}")
                    resultado['error_malla'] = str(e)
            else:
                print("--- (calcular_malla_turnos) ⚠️ ADVERTENCIA: turnos no proporcionado, no se puede generar malla")
            
            # Almacenar resultado
            resultado['posiciones_equitativas'] = posiciones_equitativas
            resultado['secuencia_madre'] = secuencia_madre
            resultado['success'] = True
            
        except Exception as e:
            print(f"--- (calcular_malla_turnos) ❌ ERROR en escenario 2: {str(e)}")
            import traceback
            print(f"--- (calcular_malla_turnos) Traceback: {traceback.format_exc()}")
            resultado['error'] = str(e)
            resultado['success'] = False
    
    # ESCENARIO 3: De regular a especial
    elif escenario == 3:
        print("--- (calcular_malla_turnos) ESCENARIO 3: De regular a especial")
        print("--- (calcular_malla_turnos) Lógica: El último día histórico es regular y el primer día del nuevo período es especial")
        
        try:
            # Validaciones iniciales
            if not lista_empleados_calcular:
                print("--- (calcular_malla_turnos) ⚠️ ERROR: lista_empleados_calcular está vacía")
                resultado['error'] = 'No hay empleados para calcular'
                return resultado
            
            if not secuencia:
                print("--- (calcular_malla_turnos) ⚠️ ERROR: secuencia no proporcionada o está vacía")
                resultado['error'] = 'Secuencia no proporcionada'
                return resultado
            
            if df_historico is None or df_historico.empty:
                print("--- (calcular_malla_turnos) ⚠️ ADVERTENCIA: df_historico no disponible o está vacío")
                print("--- (calcular_malla_turnos) El seleccionador_equitativo requiere histórico para funcionar correctamente")
                # Continuar pero sin histórico (puede generar resultados menos precisos)
            
            print("--- (calcular_malla_turnos) Validaciones completadas:")
            print(f"--- (calcular_malla_turnos)   - Empleados a calcular: {len(lista_empleados_calcular)}")
            print(f"--- (calcular_malla_turnos)   - Longitud de secuencia: {len(secuencia)}")
            print(f"--- (calcular_malla_turnos)   - Histórico disponible: {df_historico is not None and not df_historico.empty if df_historico is not None else False}")
            
            # Calcular secuencia madre (encuentra la frecuencia más corta eliminando duplicados consecutivos)
            print("\n--- (calcular_malla_turnos) Calculando secuencia madre...")
            secuencia_madre = calcular_secuencia_madre(secuencia, multiplicador)
            print(f"--- (calcular_malla_turnos) Secuencia madre calculada: {secuencia_madre}")
            print(f"--- (calcular_malla_turnos) Longitud secuencia madre: {len(secuencia_madre)}")
            
            # Extender secuencia si es menor que la cantidad de empleados
            # Esto se hace DESPUÉS de calcular la secuencia madre para usar la frecuencia más corta
            cantidad_empleados = len(lista_empleados_calcular)
            if len(secuencia) < cantidad_empleados:
                print(f"\n--- (calcular_malla_turnos) Extendiendo secuencia: {len(secuencia)} < {cantidad_empleados}")
                print(f"--- (calcular_malla_turnos) Secuencia original: {secuencia}")
                
                # Calcular cuántas veces repetir la secuencia completa
                veces_repetir = cantidad_empleados // len(secuencia)
                elementos_adicionales = cantidad_empleados % len(secuencia)
                
                # Repetir la secuencia completa
                secuencia_extendida = secuencia * veces_repetir
                
                # Agregar elementos adicionales si es necesario
                if elementos_adicionales > 0:
                    secuencia_extendida.extend(secuencia[:elementos_adicionales])
                
                secuencia = secuencia_extendida
                print(f"--- (calcular_malla_turnos) Secuencia extendida: {secuencia}")
                print(f"--- (calcular_malla_turnos) Nueva longitud: {len(secuencia)}")
            else:
                print(f"\n--- (calcular_malla_turnos) No es necesario extender secuencia: {len(secuencia)} >= {cantidad_empleados}")
            
            # Llamar a seleccionador_equitativo
            print("\n--- (calcular_malla_turnos) Llamando a seleccionador_equitativo...")
            print("--- (calcular_malla_turnos) Parámetros:")
            print(f"--- (calcular_malla_turnos)   - list_empleados: {len(lista_empleados_calcular)} empleados")
            print(f"--- (calcular_malla_turnos)   - secuencia_jornadas: {len(secuencia)} elementos")
            print(f"--- (calcular_malla_turnos)   - secuencia_madre_jornadas: {len(secuencia_madre)} elementos")
            print(f"--- (calcular_malla_turnos)   - grupo: {grupo if grupo else 'None'}")
            
            # Asegurar que df_historico tenga el formato correcto (procesado por semana)
            # Si está vacío o None, crear un DataFrame vacío con las columnas esperadas
            if df_historico is None or df_historico.empty:
                df_historico_para_seleccionador = pd.DataFrame(columns=['Empleado', 'NombreEmpleado', 'Cargo'])
                print("--- (calcular_malla_turnos) ⚠️ df_historico está vacío o None, usando DataFrame vacío con columnas esperadas")
            else:
                # Verificar que tenga las columnas esperadas del formato procesado
                columnas_esperadas = ['Empleado', 'NombreEmpleado', 'Cargo']
                if all(col in df_historico.columns for col in columnas_esperadas):
                    df_historico_para_seleccionador = df_historico
                    print("--- (calcular_malla_turnos) ✅ df_historico tiene el formato correcto (procesado por semana)")
                else:
                    # Si no tiene el formato correcto, crear DataFrame vacío
                    df_historico_para_seleccionador = pd.DataFrame(columns=columnas_esperadas)
                    print(f"--- (calcular_malla_turnos) ⚠️ df_historico no tiene el formato esperado. Columnas: {list(df_historico.columns)}")
                    print("--- (calcular_malla_turnos) Usando DataFrame vacío con columnas esperadas")
            
            posiciones_equitativas = seleccionador_equitativo(
                list_empleados=lista_empleados_calcular,
                list_secuencia_extendida=secuencia,
                df_historico=df_historico_para_seleccionador,
                dict_restricciones=None,
                dict_jornadas_iniciales_forzadas=jornadas_iniciales_forzadas
            )
            
            print("\n--- (calcular_malla_turnos) ✅ seleccionador_equitativo completado exitosamente")
            print(f"--- (calcular_malla_turnos) Posiciones asignadas: {len(posiciones_equitativas)} empleados")
            print(f"--- (calcular_malla_turnos) Posiciones: {posiciones_equitativas}")
            
            # Generar malla desde posiciones
            if turnos:
                print("\n--- (calcular_malla_turnos) Generando malla desde posiciones equitativas...")
                try:
                    df_malla = generar_malla_desde_posiciones(
                        posiciones_equitativas=posiciones_equitativas,
                        secuencia=secuencia,
                        lista_empleados_calcular=lista_empleados_calcular,
                        fecha_inicio=fecha_inicio,
                        fecha_fin=fecha_fin,
                        turnos=turnos,
                        grupo=grupo,
                        dias_festivos=dias_festivos,
                        df_historico=df_historico_original  # Pasar histórico original para concatenar
                    )
                    
                    print(f"\n--- (calcular_malla_turnos) ✅ Malla generada exitosamente: {len(df_malla)} asignaciones")
                    resultado['df_malla'] = df_malla
                    resultado['total_asignaciones'] = len(df_malla)
                except Exception as e:
                    print(f"--- (calcular_malla_turnos) ❌ ERROR al generar malla: {str(e)}")
                    import traceback
                    print(f"--- (calcular_malla_turnos) Traceback: {traceback.format_exc()}")
                    resultado['error_malla'] = str(e)
            else:
                print("--- (calcular_malla_turnos) ⚠️ ADVERTENCIA: turnos no proporcionado, no se puede generar malla")
            
            # Almacenar resultado
            resultado['posiciones_equitativas'] = posiciones_equitativas
            resultado['secuencia_madre'] = secuencia_madre
            resultado['success'] = True
            
        except Exception as e:
            print(f"--- (calcular_malla_turnos) ❌ ERROR en escenario 3: {str(e)}")
            import traceback
            print(f"--- (calcular_malla_turnos) Traceback: {traceback.format_exc()}")
            resultado['error'] = str(e)
            resultado['success'] = False
    
    # ESCENARIO 4: De especial a especial
    elif escenario == 4:
        print("--- (calcular_malla_turnos) ESCENARIO 4: De especial a especial")
        print("--- (calcular_malla_turnos) Lógica: Ambos días (histórico y nuevo) son especiales")
        
        try:
            # Validaciones iniciales
            if not lista_empleados_calcular:
                print("--- (calcular_malla_turnos) ⚠️ ERROR: lista_empleados_calcular está vacía")
                resultado['error'] = 'No hay empleados para calcular'
                return resultado
            
            if not secuencia:
                print("--- (calcular_malla_turnos) ⚠️ ERROR: secuencia no proporcionada o está vacía")
                resultado['error'] = 'Secuencia no proporcionada'
                return resultado
            
            if df_historico is None or df_historico.empty:
                print("--- (calcular_malla_turnos) ⚠️ ADVERTENCIA: df_historico no disponible o está vacío")
                print("--- (calcular_malla_turnos) El seleccionador_equitativo requiere histórico para funcionar correctamente")
                # Continuar pero sin histórico (puede generar resultados menos precisos)
            
            print("--- (calcular_malla_turnos) Validaciones completadas:")
            print(f"--- (calcular_malla_turnos)   - Empleados a calcular: {len(lista_empleados_calcular)}")
            print(f"--- (calcular_malla_turnos)   - Longitud de secuencia: {len(secuencia)}")
            print(f"--- (calcular_malla_turnos)   - Histórico disponible: {df_historico is not None and not df_historico.empty if df_historico is not None else False}")
            
            # Calcular secuencia madre (encuentra la frecuencia más corta eliminando duplicados consecutivos)
            print("\n--- (calcular_malla_turnos) Calculando secuencia madre...")
            secuencia_madre = calcular_secuencia_madre(secuencia, multiplicador)
            print(f"--- (calcular_malla_turnos) Secuencia madre calculada: {secuencia_madre}")
            print(f"--- (calcular_malla_turnos) Longitud secuencia madre: {len(secuencia_madre)}")
            
            # Extender secuencia si es menor que la cantidad de empleados
            # Esto se hace DESPUÉS de calcular la secuencia madre para usar la frecuencia más corta
            cantidad_empleados = len(lista_empleados_calcular)
            if len(secuencia) < cantidad_empleados:
                print(f"\n--- (calcular_malla_turnos) Extendiendo secuencia: {len(secuencia)} < {cantidad_empleados}")
                print(f"--- (calcular_malla_turnos) Secuencia original: {secuencia}")
                
                # Calcular cuántas veces repetir la secuencia completa
                veces_repetir = cantidad_empleados // len(secuencia)
                elementos_adicionales = cantidad_empleados % len(secuencia)
                
                # Repetir la secuencia completa
                secuencia_extendida = secuencia * veces_repetir
                
                # Agregar elementos adicionales si es necesario
                if elementos_adicionales > 0:
                    secuencia_extendida.extend(secuencia[:elementos_adicionales])
                
                secuencia = secuencia_extendida
                print(f"--- (calcular_malla_turnos) Secuencia extendida: {secuencia}")
                print(f"--- (calcular_malla_turnos) Nueva longitud: {len(secuencia)}")
            else:
                print(f"\n--- (calcular_malla_turnos) No es necesario extender secuencia: {len(secuencia)} >= {cantidad_empleados}")
            
            # Llamar a seleccionador_equitativo
            print("\n--- (calcular_malla_turnos) Llamando a seleccionador_equitativo...")
            print("--- (calcular_malla_turnos) Parámetros:")
            print(f"--- (calcular_malla_turnos)   - list_empleados: {len(lista_empleados_calcular)} empleados")
            print(f"--- (calcular_malla_turnos)   - secuencia_jornadas: {len(secuencia)} elementos")
            print(f"--- (calcular_malla_turnos)   - secuencia_madre_jornadas: {len(secuencia_madre)} elementos")
            print(f"--- (calcular_malla_turnos)   - grupo: {grupo if grupo else 'None'}")
            
            # Asegurar que df_historico tenga el formato correcto (procesado por semana)
            # Si está vacío o None, crear un DataFrame vacío con las columnas esperadas
            if df_historico is None or df_historico.empty:
                df_historico_para_seleccionador = pd.DataFrame(columns=['Empleado', 'NombreEmpleado', 'Cargo'])
                print("--- (calcular_malla_turnos) ⚠️ df_historico está vacío o None, usando DataFrame vacío con columnas esperadas")
            else:
                # Verificar que tenga las columnas esperadas del formato procesado
                columnas_esperadas = ['Empleado', 'NombreEmpleado', 'Cargo']
                if all(col in df_historico.columns for col in columnas_esperadas):
                    df_historico_para_seleccionador = df_historico
                    print("--- (calcular_malla_turnos) ✅ df_historico tiene el formato correcto (procesado por semana)")
                else:
                    # Si no tiene el formato correcto, crear DataFrame vacío
                    df_historico_para_seleccionador = pd.DataFrame(columns=columnas_esperadas)
                    print(f"--- (calcular_malla_turnos) ⚠️ df_historico no tiene el formato esperado. Columnas: {list(df_historico.columns)}")
                    print("--- (calcular_malla_turnos) Usando DataFrame vacío con columnas esperadas")
            
            posiciones_equitativas = seleccionador_equitativo(
                list_empleados=lista_empleados_calcular,
                list_secuencia_extendida=secuencia,
                df_historico=df_historico_para_seleccionador,
                dict_restricciones=None,
                dict_jornadas_iniciales_forzadas=jornadas_iniciales_forzadas
            )
            
            print("\n--- (calcular_malla_turnos) ✅ seleccionador_equitativo completado exitosamente")
            print(f"--- (calcular_malla_turnos) Posiciones asignadas: {len(posiciones_equitativas)} empleados")
            print(f"--- (calcular_malla_turnos) Posiciones: {posiciones_equitativas}")
            
            # Generar malla desde posiciones
            if turnos:
                print("\n--- (calcular_malla_turnos) Generando malla desde posiciones equitativas...")
                # Verificar estado del histórico original antes de generar malla
                print(f"--- (calcular_malla_turnos) DEBUG ESCENARIO 4 - Estado del histórico original:")
                print(f"--- (calcular_malla_turnos)   - df_historico_original es None: {df_historico_original is None}")
                if df_historico_original is not None:
                    print(f"--- (calcular_malla_turnos)   - df_historico_original está vacío: {df_historico_original.empty}")
                    print(f"--- (calcular_malla_turnos)   - df_historico_original tiene {len(df_historico_original)} filas")
                    print(f"--- (calcular_malla_turnos)   - Columnas en df_historico_original: {list(df_historico_original.columns)}")
                    if not df_historico_original.empty:
                        # Mostrar rango de fechas si tiene columna de fecha
                        if 'fecha' in df_historico_original.columns:
                            print(f"--- (calcular_malla_turnos)   - Rango de fechas: {df_historico_original['fecha'].min()} a {df_historico_original['fecha'].max()}")
                        elif 'Día' in df_historico_original.columns:
                            print(f"--- (calcular_malla_turnos)   - Rango de fechas (Día): {df_historico_original['Día'].min()} a {df_historico_original['Día'].max()}")
                else:
                    print("--- (calcular_malla_turnos)   - ⚠️ ADVERTENCIA: df_historico_original es None, no se concatenará histórico")
                
                try:
                    df_malla = generar_malla_desde_posiciones(
                        posiciones_equitativas=posiciones_equitativas,
                        secuencia=secuencia,
                        lista_empleados_calcular=lista_empleados_calcular,
                        fecha_inicio=fecha_inicio,
                        fecha_fin=fecha_fin,
                        turnos=turnos,
                        grupo=grupo,
                        dias_festivos=dias_festivos,
                        df_historico=df_historico_original  # Pasar histórico original para concatenar
                    )
                    
                    print(f"\n--- (calcular_malla_turnos) ✅ Malla generada exitosamente: {len(df_malla)} asignaciones")
                    # Verificar si el histórico se concatenó correctamente
                    if df_historico_original is not None and not df_historico_original.empty:
                        print(f"--- (calcular_malla_turnos) DEBUG ESCENARIO 4 - Verificando concatenación del histórico:")
                        print(f"--- (calcular_malla_turnos)   - Histórico original tenía {len(df_historico_original)} filas")
                        print(f"--- (calcular_malla_turnos)   - Malla generada tiene {len(df_malla)} filas")
                        # Verificar si hay fechas del histórico en la malla
                        if 'fecha' in df_historico_original.columns:
                            fechas_historicas = set(df_historico_original['fecha'].astype(str).unique())
                        elif 'Día' in df_historico_original.columns:
                            fechas_historicas = set(df_historico_original['Día'].astype(str).unique())
                        else:
                            fechas_historicas = set()
                        
                        if 'Día' in df_malla.columns:
                            fechas_en_malla = set(df_malla['Día'].astype(str).unique())
                            fechas_historicas_en_malla = fechas_historicas.intersection(fechas_en_malla)
                            print(f"--- (calcular_malla_turnos)   - Fechas históricas en malla: {len(fechas_historicas_en_malla)} de {len(fechas_historicas)}")
                            if len(fechas_historicas_en_malla) == 0 and len(fechas_historicas) > 0:
                                print(f"--- (calcular_malla_turnos)   - ⚠️ ADVERTENCIA: No se encontraron fechas históricas en la malla generada")
                    
                    resultado['df_malla'] = df_malla
                    resultado['total_asignaciones'] = len(df_malla)
                except Exception as e:
                    print(f"--- (calcular_malla_turnos) ❌ ERROR al generar malla: {str(e)}")
                    import traceback
                    print(f"--- (calcular_malla_turnos) Traceback: {traceback.format_exc()}")
                    resultado['error_malla'] = str(e)
            else:
                print("--- (calcular_malla_turnos) ⚠️ ADVERTENCIA: turnos no proporcionado, no se puede generar malla")
            
            # Almacenar resultado
            resultado['posiciones_equitativas'] = posiciones_equitativas
            resultado['secuencia_madre'] = secuencia_madre
            resultado['success'] = True
            
        except Exception as e:
            print(f"--- (calcular_malla_turnos) ❌ ERROR en escenario 4: {str(e)}")
            import traceback
            print(f"--- (calcular_malla_turnos) Traceback: {traceback.format_exc()}")
            resultado['error'] = str(e)
            resultado['success'] = False
    
    print("\n" + "="*80)
    print("=== (calcular_malla_turnos) Fin del cálculo de malla ===")
    print("="*80 + "\n")
    
    return resultado


def generar_malla_desde_posiciones(
    posiciones_equitativas: dict,
    secuencia: list,
    lista_empleados_calcular: list,
    fecha_inicio: str,
    fecha_fin: str,
    turnos: list,
    grupo: str = None,
    dias_festivos: list = None,
    df_historico: pd.DataFrame = None
) -> pd.DataFrame:
    """
    Genera un DataFrame de malla de turnos desde las posiciones equitativas.
    
    Esta función transforma las posiciones equitativas (dict empleado -> posición) en un DataFrame
    de malla de turnos para días regulares, agrupando por semana y asignando el mismo turno
    para todos los días regulares de cada semana según la jornada correspondiente.
    
    Args:
        posiciones_equitativas (dict): Diccionario {empleado_id: posición_inicial} del seleccionador_equitativo
        secuencia (list): Lista de jornadas ordenadas (secuencia de rotación de jornadas, no turnos)
        lista_empleados_calcular (list): Lista de IDs de empleados a calcular
        fecha_inicio (str): Fecha de inicio en formato 'YYYY-MM-DD'
        fecha_fin (str): Fecha de fin en formato 'YYYY-MM-DD'
        turnos (list): Lista de diccionarios con 'turno', 'cantidad', 'jornada'
        grupo (str, optional): Nombre del grupo para cargar turnos_info. Defaults to None.
        dias_festivos (list, optional): Lista de fechas festivas para identificar días regulares. Defaults to None.
        df_historico (pd.DataFrame, optional): DataFrame histórico para concatenar. Defaults to None.
    
    Returns:
        pd.DataFrame: DataFrame con columnas ['Día', 'Turno', 'Empleado'] con las asignaciones de turnos
    
    Note:
        - La secuencia contiene jornadas (manana, tarde, noche, etc.), no turnos directamente
        - El mismo turno se asigna para todos los días regulares de cada semana
        - Si hay histórico, se concatena con las nuevas asignaciones
    """
    print("\n" + "="*80)
    print("=== (generar_malla_desde_posiciones) Inicio de generación de malla ===")
    print("="*80 + "\n")
    
    # Validaciones iniciales
    if not posiciones_equitativas:
        print("--- (generar_malla_desde_posiciones) ⚠️ ERROR: posiciones_equitativas está vacío")
        return pd.DataFrame(columns=['Día', 'Turno', 'Empleado'])
    
    if not secuencia:
        print("--- (generar_malla_desde_posiciones) ⚠️ ERROR: secuencia está vacía")
        return pd.DataFrame(columns=['Día', 'Turno', 'Empleado'])
    
    if not lista_empleados_calcular:
        print("--- (generar_malla_desde_posiciones) ⚠️ ERROR: lista_empleados_calcular está vacía")
        return pd.DataFrame(columns=['Día', 'Turno', 'Empleado'])
    
    # Cargar turnos_info si se proporciona grupo
    turnos_info = {}
    if grupo:
        turnos_info = cargar_turnos_info(grupo)
        print(f"--- (generar_malla_desde_posiciones) Turnos info cargado: {len(turnos_info)} turnos")
    
    # Normalizar secuencia de jornadas
    secuencia_normalizada = [normalizar_jornada(j) for j in secuencia]
    print(f"--- (generar_malla_desde_posiciones) Secuencia normalizada: {secuencia_normalizada}")
    
    # Convertir fechas a datetime
    fecha_inicio_dt = datetime.strptime(fecha_inicio, '%Y-%m-%d')
    fecha_fin_dt = datetime.strptime(fecha_fin, '%Y-%m-%d')
    
    # Identificar días regulares y agrupar por semana
    print("\n--- (generar_malla_desde_posiciones) Identificando días regulares...")
    
    # Si hay histórico, identificar qué días ya están asignados para no sobrescribirlos
    dias_ya_asignados = set()
    if df_historico is not None and not df_historico.empty:
        print(f"\n--- (generar_malla_desde_posiciones) DEBUG: Procesando histórico para identificar días ya asignados")
        print(f"--- (generar_malla_desde_posiciones) DEBUG: df_historico tiene {len(df_historico)} filas")
        print(f"--- (generar_malla_desde_posiciones) DEBUG: Columnas en df_historico: {list(df_historico.columns)}")
        
        # Normalizar columnas del histórico si es necesario
        df_historico_temp = df_historico.copy()
        if 'fecha' in df_historico_temp.columns and 'Día' not in df_historico_temp.columns:
            df_historico_temp['Día'] = pd.to_datetime(df_historico_temp['fecha']).dt.strftime('%Y-%m-%d')
            print(f"--- (generar_malla_desde_posiciones) DEBUG: Normalizada columna 'fecha' a 'Día'")
        elif 'Día' in df_historico_temp.columns:
            if pd.api.types.is_datetime64_any_dtype(df_historico_temp['Día']):
                df_historico_temp['Día'] = df_historico_temp['Día'].dt.strftime('%Y-%m-%d')
                print(f"--- (generar_malla_desde_posiciones) DEBUG: Convertida columna 'Día' de datetime a string")
        
        # Obtener conjunto de días ya asignados
        if 'Día' in df_historico_temp.columns:
            dias_ya_asignados = set(df_historico_temp['Día'].astype(str).unique())
            print(f"--- (generar_malla_desde_posiciones) Días ya asignados en histórico: {len(dias_ya_asignados)}")
            if len(dias_ya_asignados) > 0:
                ejemplo_fechas = list(dias_ya_asignados)[:5]
                print(f"--- (generar_malla_desde_posiciones) Ejemplo de fechas ya asignadas: {ejemplo_fechas}")
        else:
            print(f"--- (generar_malla_desde_posiciones) ⚠️ ADVERTENCIA: No se encontró columna 'Día' o 'fecha' en histórico")
    else:
        print(f"--- (generar_malla_desde_posiciones) DEBUG: No hay histórico o está vacío (df_historico es None: {df_historico is None})")
    
    # ========================================================================
    # DETECTAR SI EL PERÍODO TERMINA EN DÍA ESPECIAL
    # Si termina en día especial, necesitamos calcular los días regulares
    # de la semana siguiente para validar correctamente los días especiales finales
    # ========================================================================
    fecha_fin_es_especial = es_dia_especial(fecha_fin, dias_festivos)
    fecha_fin_extendida = fecha_fin_dt  # Por defecto, usar fecha_fin original
    
    if fecha_fin_es_especial:
        print(f"--- (generar_malla_desde_posiciones) ⚠️ El período termina en día especial: {fecha_fin}")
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
        print(f"--- (generar_malla_desde_posiciones) Extendiendo cálculo hasta: {fecha_fin_extendida.strftime('%Y-%m-%d')} (solo para cálculo de días especiales)")
    else:
        print(f"--- (generar_malla_desde_posiciones) El período termina en día regular: {fecha_fin}")
    
    dias_regulares = []
    fecha_actual = fecha_inicio_dt
    fecha_limite_calculo = fecha_fin_extendida if fecha_fin_es_especial else fecha_fin_dt
    
    while fecha_actual <= fecha_limite_calculo:
        fecha_str = fecha_actual.strftime('%Y-%m-%d')
        # Solo agregar días regulares (no especiales)
        if not es_dia_especial(fecha_str, dias_festivos):
            # Si estamos dentro del período original, agregar siempre (si no está ya asignado)
            if fecha_actual <= fecha_fin_dt:
                if fecha_str not in dias_ya_asignados:
                    dias_regulares.append(fecha_str)
            elif fecha_fin_es_especial and fecha_actual > fecha_fin_dt:
                # Si estamos fuera del período original, agregar siempre (no verificar histórico)
                # porque estos días son solo para cálculo
                dias_regulares.append(fecha_str)
        fecha_actual += timedelta(days=1)
    
    if fecha_fin_es_especial:
        dias_fuera_periodo = [d for d in dias_regulares if datetime.strptime(d, '%Y-%m-%d') > fecha_fin_dt]
        dias_dentro_periodo = [d for d in dias_regulares if datetime.strptime(d, '%Y-%m-%d') <= fecha_fin_dt]
        print(f"--- (generar_malla_desde_posiciones) Días regulares dentro del período: {len(dias_dentro_periodo)}")
        print(f"--- (generar_malla_desde_posiciones) Días regulares fuera del período (solo para cálculo): {len(dias_fuera_periodo)}")
        if dias_fuera_periodo:
            print(f"--- (generar_malla_desde_posiciones) Días regulares fuera del período: {dias_fuera_periodo[:5]}{'...' if len(dias_fuera_periodo) > 5 else ''}")
    
    print(f"--- (generar_malla_desde_posiciones) Días regulares identificados (excluyendo ya asignados): {len(dias_regulares)}")
    
    if not dias_regulares:
        print("--- (generar_malla_desde_posiciones) ⚠️ ADVERTENCIA: No hay días regulares en el período")
        return pd.DataFrame(columns=['Día', 'Turno', 'Empleado'])
    
    # Agrupar días regulares por semana
    print("\n--- (generar_malla_desde_posiciones) Agrupando días regulares por semana...")
    semanas_dict = {}  # {semana_key: [fechas]}
    
    for fecha_str in dias_regulares:
        fecha_dt = datetime.strptime(fecha_str, '%Y-%m-%d')
        # Calcular el lunes de la semana
        lunes_semana = fecha_dt - timedelta(days=fecha_dt.weekday())
        semana_key = lunes_semana.strftime('%Y-%m-%d')
        
        if semana_key not in semanas_dict:
            semanas_dict[semana_key] = []
        semanas_dict[semana_key].append(fecha_str)
    
    # Ordenar semanas por fecha
    semanas_ordenadas = sorted(semanas_dict.items(), key=lambda x: x[0])
    print(f"--- (generar_malla_desde_posiciones) Semanas identificadas: {len(semanas_ordenadas)}")
    
    # Calcular jornada por empleado y semana, y generar asignaciones
    print("\n--- (generar_malla_desde_posiciones) Generando asignaciones por semana...")
    asignaciones = []
    
    for semana_idx, (semana_key, fechas_semana) in enumerate(semanas_ordenadas):
        print(f"\n--- (generar_malla_desde_posiciones) Procesando semana {semana_idx + 1} (lunes: {semana_key})")
        print(f"--- (generar_malla_desde_posiciones) Días regulares de la semana: {len(fechas_semana)}")
        
        # Primero, agrupar empleados por jornada para esta semana
        empleados_por_jornada = {}  # {jornada: [(empleado_id, posicion_inicial)]}
        
        for empleado_id in lista_empleados_calcular:
            # Obtener posición inicial del empleado (default: 0 si no existe)
            # Esta posición es la última que tuvo en el histórico según seleccionador_equitativo
            posicion_inicial = posiciones_equitativas.get(empleado_id, 0)
            
            # Para la primera semana (semana_idx=0), usar la posición siguiente a la del histórico
            # Para semanas siguientes, avanzar normalmente en la secuencia
            if semana_idx == 0:
                # Avanzar una posición desde la última del histórico
                posicion_secuencia = (posicion_inicial) % len(secuencia_normalizada)
            else:
                # Para semanas siguientes, avanzar normalmente
                posicion_secuencia = (posicion_inicial + semana_idx) % len(secuencia_normalizada)
            
            jornada = secuencia_normalizada[posicion_secuencia]
            
            if jornada not in empleados_por_jornada:
                empleados_por_jornada[jornada] = []
            empleados_por_jornada[jornada].append((empleado_id, posicion_inicial))
        
        # Para cada jornada, distribuir empleados entre turnos según cantidades
        for jornada, empleados_jornada in empleados_por_jornada.items():
            print(f"\n--- (generar_malla_desde_posiciones) Jornada '{jornada}': {len(empleados_jornada)} empleados")
            
            # Obtener turnos disponibles para esta jornada
            turnos_disponibles = mapear_jornada_a_turnos(jornada, turnos, turnos_info)
            
            if not turnos_disponibles:
                print(f"--- (generar_malla_desde_posiciones) ⚠️ ADVERTENCIA: Jornada '{jornada}' sin turnos disponibles")
                # Asignar None a todos los empleados de esta jornada
                for empleado_id, posicion_inicial in empleados_jornada:
                    for fecha_str in fechas_semana:
                        asignaciones.append({
                            'Día': fecha_str,
                            'Turno': None,
                            'Empleado': empleado_id
                        })
                continue
            
            # Crear lista de turnos con sus cantidades requeridas
            turnos_con_cantidad = []
            for turno_nombre in turnos_disponibles:
                # Buscar el turno en la lista original para obtener su cantidad
                turno_data = next((t for t in turnos if t.get('turno') == turno_nombre), None)
                if turno_data:
                    cantidad = turno_data.get('cantidad', 0)
                    if cantidad > 0:
                        turnos_con_cantidad.append({
                            'turno': turno_nombre,
                            'cantidad': cantidad
                        })
            
            if not turnos_con_cantidad:
                print(f"--- (generar_malla_desde_posiciones) ⚠️ ADVERTENCIA: Jornada '{jornada}' sin turnos con cantidad > 0")
                # Asignar el primer turno disponible a todos
                turno_por_defecto = turnos_disponibles[0]
                for empleado_id, posicion_inicial in empleados_jornada:
                    for fecha_str in fechas_semana:
                        asignaciones.append({
                            'Día': fecha_str,
                            'Turno': turno_por_defecto,
                            'Empleado': empleado_id
                        })
                continue
            
            # Ordenar turnos por cantidad (mayor a menor) para asignar primero los que requieren más
            turnos_con_cantidad.sort(key=lambda x: x['cantidad'], reverse=True)
            
            # Distribuir empleados entre turnos según cantidades
            empleados_asignados = []
            turnos_asignaciones = {}  # {turno: [(empleado_id, posicion_inicial)]}
            
            for turno_info in turnos_con_cantidad:
                turno_nombre = turno_info['turno']
                cantidad_requerida = turno_info['cantidad']
                turnos_asignaciones[turno_nombre] = []
                
                # Asignar hasta la cantidad requerida
                empleados_disponibles = [e for e in empleados_jornada if e[0] not in [emp[0] for emp in empleados_asignados]]
                cantidad_a_asignar = min(cantidad_requerida, len(empleados_disponibles))
                
                for i in range(cantidad_a_asignar):
                    if empleados_disponibles:
                        empleado_info = empleados_disponibles[i]
                        turnos_asignaciones[turno_nombre].append(empleado_info)
                        empleados_asignados.append(empleado_info)
                
                print(f"--- (generar_malla_desde_posiciones)   Turno '{turno_nombre}': {len(turnos_asignaciones[turno_nombre])}/{cantidad_requerida} asignados")
            
            # Si quedan empleados sin asignar, distribuirlos equitativamente entre los turnos disponibles
            empleados_sin_asignar = [e for e in empleados_jornada if e[0] not in [emp[0] for emp in empleados_asignados]]
            if empleados_sin_asignar:
                print(f"--- (generar_malla_desde_posiciones) ⚠️ ADVERTENCIA: {len(empleados_sin_asignar)} empleados sin asignar en jornada '{jornada}', distribuyendo equitativamente")
                # Distribuir entre los turnos disponibles de forma circular
                for idx, empleado_info in enumerate(empleados_sin_asignar):
                    turno_idx = idx % len(turnos_con_cantidad)
                    turno_nombre = turnos_con_cantidad[turno_idx]['turno']
                    turnos_asignaciones[turno_nombre].append(empleado_info)
            
            # Generar asignaciones para todos los días de la semana
            asignaciones_semana_fuera_periodo = 0
            for turno_nombre, empleados_turno in turnos_asignaciones.items():
                for empleado_id, posicion_inicial in empleados_turno:
                    for fecha_str in fechas_semana:
                        fecha_dt = datetime.strptime(fecha_str, '%Y-%m-%d')
                        es_fuera_periodo = fecha_fin_es_especial and fecha_dt > fecha_fin_dt
                        if es_fuera_periodo:
                            asignaciones_semana_fuera_periodo += 1
                        asignaciones.append({
                            'Día': fecha_str,
                            'Turno': turno_nombre,
                            'Empleado': empleado_id
                        })
                    
                    if semana_idx == 0:  # Loggear solo para la primera semana para no saturar
                        print(f"--- (generar_malla_desde_posiciones)   Empleado {empleado_id}: posición_inicial={posicion_inicial}, jornada='{jornada}', turno='{turno_nombre}'")
            
            if fecha_fin_es_especial and asignaciones_semana_fuera_periodo > 0:
                print(f"--- (generar_malla_desde_posiciones) ✅ Semana {semana_idx + 1}: {asignaciones_semana_fuera_periodo} asignaciones para días fuera del período")
    
    print(f"\n--- (generar_malla_desde_posiciones) Total de asignaciones generadas: {len(asignaciones)}")
    if fecha_fin_es_especial:
        total_fuera_periodo = sum(1 for a in asignaciones if datetime.strptime(a['Día'], '%Y-%m-%d') > fecha_fin_dt)
        print(f"--- (generar_malla_desde_posiciones) Total asignaciones fuera del período: {total_fuera_periodo}")
    
    # Crear DataFrame de malla
    if not asignaciones:
        print("--- (generar_malla_desde_posiciones) ⚠️ ADVERTENCIA: No se generaron asignaciones")
        df_malla = pd.DataFrame(columns=['Día', 'Turno', 'Empleado'])
    else:
        df_malla = pd.DataFrame(asignaciones)
        # Ordenar por fecha y empleado
        df_malla = df_malla.sort_values(['Día', 'Empleado']).reset_index(drop=True)
        print(f"--- (generar_malla_desde_posiciones) DataFrame de malla creado: {len(df_malla)} filas")
    
    # Concatenar con histórico si existe
    if df_historico is not None and not df_historico.empty:
        print("\n--- (generar_malla_desde_posiciones) Concatenando con histórico...")
        print(f"--- (generar_malla_desde_posiciones) DEBUG: df_historico recibido tiene {len(df_historico)} filas")
        print(f"--- (generar_malla_desde_posiciones) DEBUG: Columnas en df_historico recibido: {list(df_historico.columns)}")
        print(f"--- (generar_malla_desde_posiciones) DEBUG: df_malla antes de concatenar tiene {len(df_malla)} filas")
        
        # Normalizar columnas del histórico si es necesario
        df_historico_normalizado = df_historico.copy()
        
        # Mapear columnas del histórico a formato estándar
        columnas_mapeo = {}
        if 'fecha' in df_historico_normalizado.columns and 'Día' not in df_historico_normalizado.columns:
            columnas_mapeo['fecha'] = 'Día'
        if 'turno' in df_historico_normalizado.columns and 'Turno' not in df_historico_normalizado.columns:
            columnas_mapeo['turno'] = 'Turno'
        if 'empleado_id' in df_historico_normalizado.columns and 'Empleado' not in df_historico_normalizado.columns:
            columnas_mapeo['empleado_id'] = 'Empleado'
        
        if columnas_mapeo:
            df_historico_normalizado = df_historico_normalizado.rename(columns=columnas_mapeo)
            print(f"--- (generar_malla_desde_posiciones) Columnas del histórico normalizadas: {columnas_mapeo}")
        
        # Verificar que tenga las columnas necesarias
        columnas_requeridas = ['Día', 'Turno', 'Empleado']
        columnas_faltantes = [col for col in columnas_requeridas if col not in df_historico_normalizado.columns]
        
        if columnas_faltantes:
            print(f"--- (generar_malla_desde_posiciones) ⚠️ ADVERTENCIA: El histórico no tiene las columnas requeridas: {columnas_faltantes}")
            print(f"--- (generar_malla_desde_posiciones) Columnas disponibles en histórico: {list(df_historico_normalizado.columns)}")
            print(f"--- (generar_malla_desde_posiciones) ⚠️ No se puede concatenar histórico sin las columnas requeridas")
        else:
            # Convertir Día a string si es datetime
            if pd.api.types.is_datetime64_any_dtype(df_historico_normalizado['Día']):
                df_historico_normalizado['Día'] = df_historico_normalizado['Día'].dt.strftime('%Y-%m-%d')
            
            # Convertir Empleado a int si es necesario
            if 'Empleado' in df_historico_normalizado.columns:
                df_historico_normalizado['Empleado'] = df_historico_normalizado['Empleado'].astype(int)
            
            print(f"--- (generar_malla_desde_posiciones) Histórico normalizado: {len(df_historico_normalizado)} filas")
            if not df_historico_normalizado.empty:
                # Mostrar rango de fechas del histórico
                if 'Día' in df_historico_normalizado.columns:
                    fechas_historicas = df_historico_normalizado['Día'].unique()
                    print(f"--- (generar_malla_desde_posiciones) DEBUG: Rango de fechas en histórico: {min(fechas_historicas)} a {max(fechas_historicas)}")
                    print(f"--- (generar_malla_desde_posiciones) DEBUG: Total fechas únicas en histórico: {len(fechas_historicas)}")
            
            # Concatenar
            print(f"--- (generar_malla_desde_posiciones) DEBUG: Concatenando {len(df_historico_normalizado)} filas históricas con {len(df_malla)} filas nuevas...")
            df_malla_completa = pd.concat([df_historico_normalizado, df_malla], ignore_index=True)
            print(f"--- (generar_malla_desde_posiciones) DEBUG: Después de concatenar: {len(df_malla_completa)} filas totales")
            
            # Eliminar duplicados (mantener los nuevos sobre los históricos)
            # Considerar duplicado si tiene mismo Día y Empleado
            antes_duplicados = len(df_malla_completa)
            df_malla_completa = df_malla_completa.drop_duplicates(subset=['Día', 'Empleado'], keep='last')
            duplicados_eliminados = antes_duplicados - len(df_malla_completa)
            
            if duplicados_eliminados > 0:
                print(f"--- (generar_malla_desde_posiciones) Duplicados eliminados: {duplicados_eliminados} (se mantuvieron las nuevas asignaciones)")
            
            # Ordenar por fecha y empleado
            df_malla_completa = df_malla_completa.sort_values(['Día', 'Empleado']).reset_index(drop=True)
            
            df_malla = df_malla_completa
            print(f"--- (generar_malla_desde_posiciones) ✅ Malla completa (histórico + nuevo): {len(df_malla)} filas")
            if not df_malla.empty and 'Día' in df_malla.columns:
                fechas_finales = df_malla['Día'].unique()
                print(f"--- (generar_malla_desde_posiciones) DEBUG: Rango de fechas en malla final: {min(fechas_finales)} a {max(fechas_finales)}")
                print(f"--- (generar_malla_desde_posiciones) DEBUG: Total fechas únicas en malla final: {len(fechas_finales)}")
    else:
        print("--- (generar_malla_desde_posiciones) No hay histórico para concatenar")
        if df_historico is None:
            print("--- (generar_malla_desde_posiciones) DEBUG: df_historico es None")
        elif df_historico.empty:
            print("--- (generar_malla_desde_posiciones) DEBUG: df_historico está vacío")
    
    # NOTA: NO filtramos aquí los días fuera del período
    # Esto se hace en views.py DESPUÉS de preparar asignaciones_futuras_regulares
    # para que los días fuera del período estén disponibles para validar días especiales
    # pero NO se incluyan en el resultado final
    
    print("\n" + "="*80)
    print("=== (generar_malla_desde_posiciones) Fin de generación de malla ===")
    print("="*80 + "\n")
    
    return df_malla


def obtener_empleados_jornada_dia_especial(
    fecha_dia_especial: str,
    cargo: str,
    jornada_deseada: str,
    asignaciones_periodo_anterior: list = None,
    grupo: str = None
) -> dict:
    """
    Obtiene los empleados que trabajaron una jornada específica en un día especial.
    
    Args:
        fecha_dia_especial (str): Fecha del día especial en formato 'YYYY-MM-DD'
        cargo (str): Cargo/especialidad
        jornada_deseada (str): Jornada a buscar (ej: "noche")
        asignaciones_periodo_anterior (list, optional): Lista de asignaciones del período anterior. Defaults to None.
        grupo (str, optional): Grupo para cargar turnos_info y mapear turnos a jornadas. Defaults to None.
    
    Returns:
        dict: Diccionario con formato {empleado_id: jornada_deseada} para usar en jornadas_iniciales_forzadas
    """
    print("\n" + "="*80)
    print("=== (obtener_empleados_jornada_dia_especial) Obteniendo empleados con jornada en día especial ===")
    print("="*80 + "\n")
    print(f"--- (obtener_empleados_jornada_dia_especial) Fecha día especial: {fecha_dia_especial}")
    print(f"--- (obtener_empleados_jornada_dia_especial) Cargo: {cargo}")
    print(f"--- (obtener_empleados_jornada_dia_especial) Jornada deseada: {jornada_deseada}")
    
    # Normalizar jornada deseada
    jornada_deseada_normalizada = normalizar_jornada(jornada_deseada)
    print(f"--- (obtener_empleados_jornada_dia_especial) Jornada normalizada: {jornada_deseada_normalizada}")
    
    # Cargar turnos_info para mapear turnos a jornadas
    turnos_info = {}
    if grupo:
        turnos_info = cargar_turnos_info(grupo)
        print(f"--- (obtener_empleados_jornada_dia_especial) Turnos info cargado: {len(turnos_info)} turnos")
    
    # Función auxiliar para mapear turno a jornada
    def mapear_turno_a_jornada(turno: str) -> str:
        """Mapea un turno a su jornada correspondiente."""
        if pd.isna(turno) or turno == '' or turno is None:
            return ''
        turno_str = str(turno).strip()
        if turno_str in turnos_info:
            jornada_raw = turnos_info[turno_str]
            return normalizar_jornada(jornada_raw)
        # Si no se encuentra mapeo, usar el turno como jornada (normalizado)
        return normalizar_jornada(turno_str)
    
    # Obtener asignaciones del día especial
    asignaciones_dia_especial = []
    fecha_dia_especial_dt = datetime.strptime(fecha_dia_especial, '%Y-%m-%d').date()
    
    # Prioridad 1: Buscar en asignaciones_periodo_anterior
    if asignaciones_periodo_anterior:
        print("--- (obtener_empleados_jornada_dia_especial) Buscando en asignaciones_periodo_anterior...")
        for asignacion in asignaciones_periodo_anterior:
            fecha_str = asignacion.get('fecha')
            if fecha_str:
                try:
                    fecha_dt = pd.to_datetime(fecha_str)
                    if isinstance(fecha_dt, pd.Timestamp):
                        fecha_dt = fecha_dt.date()
                    elif isinstance(fecha_dt, datetime):
                        fecha_dt = fecha_dt.date()
                    else:
                        fecha_dt = datetime.strptime(fecha_str, '%Y-%m-%d').date()
                    
                    if fecha_dt == fecha_dia_especial_dt:
                        empleado_id = asignacion.get('empleado_id')
                        turno = asignacion.get('turno')
                        if empleado_id and turno:
                            asignaciones_dia_especial.append({
                                'empleado_id': int(empleado_id),
                                'turno': str(turno).strip()
                            })
                except (ValueError, TypeError) as e:
                    print(f"--- (obtener_empleados_jornada_dia_especial) ⚠️ Error procesando asignación: {e}")
                    continue
        
        print(f"--- (obtener_empleados_jornada_dia_especial) Asignaciones encontradas en período anterior: {len(asignaciones_dia_especial)}")
    
    # Prioridad 2: Si no hay suficientes asignaciones, consultar base de datos
    if not asignaciones_dia_especial:
        print("--- (obtener_empleados_jornada_dia_especial) Buscando en base de datos...")
        try:
            asignaciones_bd = AsignacionTurnoHistorica.objects.filter(
                cargo=cargo,
                fecha=fecha_dia_especial_dt
            ).values('empleado_id', 'turno')
            
            for asignacion in asignaciones_bd:
                empleado_id = asignacion.get('empleado_id')
                turno = asignacion.get('turno')
                if empleado_id and turno:
                    asignaciones_dia_especial.append({
                        'empleado_id': int(empleado_id),
                        'turno': str(turno).strip()
                    })
            
            print(f"--- (obtener_empleados_jornada_dia_especial) Asignaciones encontradas en BD: {len(asignaciones_dia_especial)}")
        except Exception as e:
            print(f"--- (obtener_empleados_jornada_dia_especial) ⚠️ Error consultando BD: {e}")
    
    # Filtrar empleados con la jornada deseada
    empleados_jornada_deseada = {}
    for asignacion in asignaciones_dia_especial:
        empleado_id = asignacion['empleado_id']
        turno = asignacion['turno']
        
        # Mapear turno a jornada
        jornada_asignacion = mapear_turno_a_jornada(turno)
        
        print(f"--- (obtener_empleados_jornada_dia_especial) Empleado {empleado_id}: turno '{turno}' -> jornada '{jornada_asignacion}'")
        
        # Verificar si la jornada coincide con la deseada
        if jornada_asignacion == jornada_deseada_normalizada:
            empleados_jornada_deseada[empleado_id] = jornada_deseada
            print(f"--- (obtener_empleados_jornada_dia_especial) ✅ Empleado {empleado_id} tiene jornada '{jornada_deseada_normalizada}'")
    
    print(f"\n--- (obtener_empleados_jornada_dia_especial) Total empleados con jornada '{jornada_deseada}': {len(empleados_jornada_deseada)}")
    print(f"--- (obtener_empleados_jornada_dia_especial) Empleados: {list(empleados_jornada_deseada.keys())}")
    print("="*80 + "\n")
    
    return empleados_jornada_deseada
