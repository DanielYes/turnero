"""
Utilidades para el procesamiento de datos históricos de mallas de turnos.
"""
import pandas as pd  # pyright: ignore[reportMissingImports]
from typing import Optional
from .rotacion_utils import normalizar_jornada
from datetime import datetime, timedelta
from .models import Empleado
from .models import AsignacionTurnoHistorica
from .generar_mallla_utils import cargar_turnos_info, es_dia_especial, obtener_tipo_primer_dia


def procesar_historico_por_semana(
    df_historico_input: pd.DataFrame,
    grupo: str = None,
    asignaciones_provisionales: list = None,
) -> pd.DataFrame:
    """
    Procesa el histórico de asignaciones de turnos para calcular la jornada más frecuente por semana.
    
    Esta función recibe un DataFrame con asignaciones históricas de turnos, las mapea a jornadas
    según el grupo especificado, agrupa las asignaciones por semana (lunes a lunes) y calcula
    la jornada más frecuente (moda) para cada empleado en cada semana. El resultado se presenta
    en formato pivotado con empleados como filas y semanas como columnas.
    
    Args:
        df_historico_input (pd.DataFrame): DataFrame con asignaciones históricas de turnos.
            Debe contener las siguientes columnas:
            - 'empleado_id' (int): ID del empleado
            - 'nombre_empleado' (str): Nombre del empleado
            - 'cargo' (str): Cargo del empleado
            - 'fecha' (datetime): Fecha de la asignación
            - 'turno' (str): Turno asignado
        grupo (str, optional): Nombre del grupo para cargar el mapeo turno->jornada desde Excel.
                               Si se proporciona, se utiliza para mapear los turnos a sus jornadas
                               correspondientes. Si no se proporciona, se usa el turno normalizado
                               como jornada. Defaults to None.
        asignaciones_provisionales (list, optional): Lista de asignaciones provisionales del
                                                    período anterior que se deben incluir en el
                                                    histórico. Cada asignación debe ser un diccionario
                                                    con las claves: 'empleado_id', 'nombre_empleado',
                                                    'cargo', 'fecha', 'turno'. Defaults to None.
    
    Returns:
        pd.DataFrame: DataFrame de pandas con el siguiente formato:
            - Columnas fijas: 'Empleado', 'NombreEmpleado', 'Cargo'
            - Columnas dinámicas: Una columna por cada semana (formato 'YYYY-MM-DD' del lunes
              de cada semana)
            - Valores: Jornadas (mañana, tarde, noche, descanso, etc.) en lugar de turnos
        
        Si el DataFrame de entrada está vacío o no tiene datos válidos, retorna un DataFrame
        vacío con las columnas fijas: 'Empleado', 'NombreEmpleado', 'Cargo'.
    
    Raises:
        ValueError: Si el DataFrame de entrada no contiene las columnas requeridas.
        Exception: Captura y registra cualquier error durante el procesamiento del histórico.
    
    Example:
        >>> # Obtener histórico de empleados activos
        >>> df_historico = obtener_historico_empleados_activos(
        ...     cargo="Enfermería",
        ...     fecha_inicio="2025-09-01",
        ...     cantidad_semanas=4
        ... )
        >>> # Procesar histórico por semana
        >>> df_procesado = procesar_historico_por_semana(
        ...     df_historico_input=df_historico,
        ...     grupo="Enfermería"
        ... )
        >>> print(f"Semanas procesadas: {len(df_procesado.columns) - 3}")
        Semanas procesadas: 4
    
    Note:
        - La función agrupa las fechas por semana (lunes a lunes) y calcula la jornada más
          frecuente (moda) para cada empleado en cada semana.
        - Si hay empate en la frecuencia de jornadas, se usa la primera que aparezca.
        - El mapeo turno->jornada se carga desde Excel usando la función cargar_turnos_info.
        - Las asignaciones provisionales se agregan al DataFrame antes del procesamiento.
    """


    print("\n" + "="*80)
    print("=== (procesar_historico_por_semana) Procesando histórico por semana ===")
    print("="*80 + "\n")
    print(f"--- (procesar_historico_por_semana) Grupo: {grupo}")
    print(f"--- (procesar_historico_por_semana) Registros en DataFrame de entrada: {len(df_historico_input)}")
    
    # Validar que el DataFrame tenga las columnas requeridas
    columnas_requeridas = ['empleado_id', 'nombre_empleado', 'cargo', 'fecha', 'turno']
    columnas_faltantes = [col for col in columnas_requeridas if col not in df_historico_input.columns]
    
    if columnas_faltantes:
        raise ValueError(f"El DataFrame debe contener las siguientes columnas: {columnas_requeridas}. "
                        f"Faltan: {columnas_faltantes}")
    
    # Validar que el DataFrame no esté vacío
    if df_historico_input.empty:
        print("--- (procesar_historico_por_semana) DataFrame de entrada está vacío")
        return pd.DataFrame(columns=['Empleado', 'NombreEmpleado', 'Cargo'])
    
    # Hacer una copia del DataFrame para no modificar el original
    df_historico = df_historico_input.copy()
    
    # Renombrar columnas si es necesario
    if 'empleado_id' in df_historico.columns:
        df_historico = df_historico.rename(columns={
            'empleado_id': 'Empleado',
            'nombre_empleado': 'NombreEmpleado',
            'cargo': 'Cargo'
        })
    
    # Asegurar que fecha sea datetime
    if 'fecha' in df_historico.columns:
        df_historico['fecha'] = pd.to_datetime(df_historico['fecha'])
    
    # Agregar asignaciones provisionales del período anterior (si existen)
    if asignaciones_provisionales and len(asignaciones_provisionales) > 0:
        print(f"--- (procesar_historico_por_semana) Agregando {len(asignaciones_provisionales)} asignaciones provisionales del período anterior")
        
        # Convertir asignaciones provisionales a DataFrame
        asignaciones_prov_df = pd.DataFrame(asignaciones_provisionales)
        
        # Validar columnas requeridas
        if all(col in asignaciones_prov_df.columns for col in ['empleado_id', 'nombre_empleado', 'cargo', 'fecha', 'turno']):
            # Renombrar columnas para que coincidan
            asignaciones_prov_df = asignaciones_prov_df.rename(columns={
                'empleado_id': 'Empleado',
                'nombre_empleado': 'NombreEmpleado',
                'cargo': 'Cargo'
            })
            
            # Asegurar que fecha sea datetime
            asignaciones_prov_df['fecha'] = pd.to_datetime(asignaciones_prov_df['fecha'])
            
            # Concatenar con el DataFrame histórico
            df_historico = pd.concat([df_historico, asignaciones_prov_df], ignore_index=True)
            print(f"--- (procesar_historico_por_semana) Total de registros después de agregar provisionales: {len(df_historico)}")
        else:
            print("--- (procesar_historico_por_semana) Advertencia: Las asignaciones provisionales no tienen el formato correcto, se omiten")
    
    # Validar que después de todo el procesamiento tengamos datos
    if df_historico.empty:
        print("--- (procesar_historico_por_semana) No hay datos para procesar después de agregar asignaciones provisionales")
        return pd.DataFrame(columns=['Empleado', 'NombreEmpleado', 'Cargo'])

    # Cargar mapeo turno->jornada desde Excel
    turnos_info = {}
    if grupo:
        turnos_info = cargar_turnos_info(grupo)
        print(f"--- (procesar_historico_por_semana) Mapeo turno->jornada cargado: {len(turnos_info)} turnos")
    
    # Función para mapear turno a jornada
    def mapear_turno_a_jornada(turno: str) -> str:
        """Mapea un turno a su jornada correspondiente."""
        if pd.isna(turno) or turno == '':
            return ''
        turno_str = str(turno).strip()
        if turno_str in turnos_info:
            jornada_raw = turnos_info[turno_str]
            return normalizar_jornada(jornada_raw)
        # Si no se encuentra mapeo, usar el turno como jornada (normalizado)
        return normalizar_jornada(turno_str)
    
    # Mapear turnos a jornadas
    df_historico['jornada'] = df_historico['turno'].apply(mapear_turno_a_jornada)
    print("--- (procesar_historico_por_semana) Turnos mapeados a jornadas correctamente")
    
    # Calcular el lunes de la semana para cada fecha (lunes = 0)
    df_historico['dia_semana'] = df_historico['fecha'].dt.dayofweek
    df_historico['dias_desde_lunes'] = df_historico['dia_semana']
    df_historico['lunes_semana'] = df_historico['fecha'] - pd.to_timedelta(df_historico['dias_desde_lunes'], unit='d')
    
    # Formatear lunes de semana como string para usar como nombre de columna
    df_historico['semana'] = df_historico['lunes_semana'].dt.strftime('%Y-%m-%d')
    
    print("--- (procesar_historico_por_semana) Fechas agrupadas por semana (lunes a lunes)")
    
    # Agrupar por empleado y semana, calcular la jornada más frecuente (moda)
    # Si hay empate, usar la primera que aparezca
    df_historico_agrupado = df_historico.groupby(['Empleado', 'NombreEmpleado', 'Cargo', 'semana'])['jornada'].apply(
        lambda x: x.mode().iloc[0] if len(x.mode()) > 0 else x.iloc[0] if len(x) > 0 else ''
    ).reset_index()
    
    # Pivotar para tener formato ancho (Empleado, NombreEmpleado, Cargo, semanas como columnas)
    df_historico_pivotado = df_historico_agrupado.pivot_table(
        index=['Empleado', 'NombreEmpleado', 'Cargo'],
        columns='semana',
        values='jornada',
        aggfunc='first'
    ).reset_index()
    
    # Ordenar las columnas de semanas por fecha
    columnas_semanas = [col for col in df_historico_pivotado.columns if col not in ['Empleado', 'NombreEmpleado', 'Cargo']]
    columnas_semanas_ordenadas = sorted(columnas_semanas, key=lambda x: pd.to_datetime(x))
    
    # Reorganizar DataFrame con columnas ordenadas
    columnas_finales = ['Empleado', 'NombreEmpleado', 'Cargo'] + columnas_semanas_ordenadas
    df_historico_final = df_historico_pivotado[columnas_finales]
    
    print(f"--- (procesar_historico_por_semana) DataFrame procesado correctamente con {len(columnas_semanas_ordenadas)} semanas")
    print(f"--- (procesar_historico_por_semana) Columnas de semanas: {columnas_semanas_ordenadas}")
    
    return df_historico_final


def obtener_historico_empleados_activos(
    cargo: str,
    fecha_inicio: str,
    cantidad_semanas: Optional[int] = 0  # O None para obtener todo el histórico
) -> pd.DataFrame:
    """
    Obtiene el histórico de asignaciones de turnos de todos los empleados activos del cargo.
    
    Esta función consulta la base de datos para obtener todas las asignaciones históricas
    de turnos correspondientes a los empleados activos de un cargo específico, dentro de un
    rango de fechas determinado. El rango se calcula retrocediendo desde la fecha de inicio
    especificada.
    
    Args:
        cargo (str): Nombre del cargo o especialidad. Se realiza una búsqueda exacta primero,
                    y si no se encuentran resultados, se intenta con búsqueda case-insensitive.
        fecha_inicio (str): Fecha de inicio del período en formato 'YYYY-MM-DD'. El rango
                           histórico se calcula retrocediendo desde esta fecha.
        cantidad_semanas (int, optional): Cantidad de semanas hacia atrás para obtener el
                                          histórico. Si es 0 o no se especifica, obtiene los
                                          últimos 30 días por defecto. Si es None, obtiene
                                          TODO el histórico disponible. Defaults to 0.
    
    Returns:
        pd.DataFrame: DataFrame de pandas con las siguientes columnas:
            - empleado_id (int): ID del empleado
            - nombre_empleado (str): Nombre del empleado
            - cargo (str): Cargo del empleado
            - fecha (datetime): Fecha de la asignación
            - turno (str): Turno asignado
        
        Si no se encuentran empleados activos para el cargo, no hay asignaciones históricas,
        o ocurre un error, retorna un DataFrame vacío con las columnas mencionadas.
    
    Raises:
        ValueError: Si la fecha_inicio no está en el formato correcto 'YYYY-MM-DD'.
        Exception: Captura y registra cualquier error durante la consulta a la base de datos.
    
    Example:
        >>> df_historico = obtener_historico_empleados_activos(
        ...     cargo="Enfermería",
        ...     fecha_inicio="2025-09-01",
        ...     cantidad_semanas=4
        ... )
        >>> print(f"Registros encontrados: {len(df_historico)}")
        Registros encontrados: 150
    
    Note:
        - La función busca empleados activos en la tabla Empleado filtrando por cargo.
        - Las asignaciones históricas se obtienen de la tabla AsignacionTurnoHistorica.
        - El rango de fechas incluye desde fecha_historico_inicio hasta fecha_historico_fin
          (día anterior a fecha_inicio).
        - Los datos se ordenan por empleado_id y fecha antes de retornarlos.
    """
    print("\n" + "="*80)
    print("=== (obtener_historico_empleados_activos) Obteniendo histórico de empleados activos ===")
    print("="*80 + "\n")
    print(f"--- (obtener_historico_empleados_activos) Cargo: {cargo}")
    print(f"--- (obtener_historico_empleados_activos) Fecha inicio: {fecha_inicio}")
    print(f"--- (obtener_historico_empleados_activos) Cantidad de semanas: {cantidad_semanas}")
    
    try:
        # Obtener todos los empleados activos del cargo
        print(f"\n--- (obtener_historico_empleados_activos) Obteniendo empleados activos del cargo: {cargo}")
        
        # Intentar primero con comparación exacta
        empleados_queryset = Empleado.objects.filter(cargo=cargo)
        total_empleados = empleados_queryset.count()
        
        # Si no se encontraron, intentar con búsqueda case-insensitive
        if total_empleados == 0:
            empleados_queryset = Empleado.objects.filter(cargo__iexact=cargo)
            total_empleados = empleados_queryset.count()
        
        if total_empleados == 0:
            print(f"--- (obtener_historico_empleados_activos) No se encontraron empleados activos para el cargo: {cargo}")
            return pd.DataFrame(columns=['empleado_id', 'nombre_empleado', 'cargo', 'fecha', 'turno'])
        
        # Obtener IDs de todos los empleados activos del cargo
        lista_empleados_activos = list(
            empleados_queryset.values_list('cod_empleado', flat=True).distinct()
        )
        # Convertir a enteros
        lista_empleados_activos_int = [int(emp) for emp in lista_empleados_activos if emp]
        
        print(f"--- (obtener_historico_empleados_activos) Empleados activos encontrados en el cargo: {len(lista_empleados_activos_int)}")
        if len(lista_empleados_activos_int) > 10:
            print(f"--- (obtener_historico_empleados_activos) IDs de empleados activos (primeros 10): {lista_empleados_activos_int[:10]}...")
        else:
            print(f"--- (obtener_historico_empleados_activos) IDs de empleados activos: {lista_empleados_activos_int}")
        
        # Convertir fecha_inicio a datetime para filtrar
        fecha_inicio_dt = datetime.strptime(fecha_inicio, '%Y-%m-%d')
        
        # Calcular rango histórico basándose en cantidad_semanas
        fecha_historico_fin = fecha_inicio_dt - timedelta(days=1)  # Hasta el día anterior a fecha_inicio
        
        if cantidad_semanas is None:
            # Obtener TODO el histórico disponible (sin límite de fecha inicial)
            fecha_historico_inicio = None
            print("--- (obtener_historico_empleados_activos) Obteniendo TODO el histórico disponible (sin límite)")
        elif cantidad_semanas > 0:
            fecha_historico_inicio = fecha_inicio_dt - timedelta(days=cantidad_semanas * 7)
            print(f"--- (obtener_historico_empleados_activos) Obteniendo histórico de las últimas {cantidad_semanas} semanas")
        else:
            # Si cantidad_semanas es 0, obtener histórico de los últimos 30 días
            fecha_historico_inicio = fecha_inicio_dt - timedelta(days=30)
            print("--- (obtener_historico_empleados_activos) Obteniendo histórico de los últimos 30 días (cantidad_semanas=0)")
        
        print("--- (obtener_historico_empleados_activos) Obteniendo histórico de asignaciones")
        if fecha_historico_inicio:
            print(f"--- (obtener_historico_empleados_activos) Rango histórico: {fecha_historico_inicio.date()} a {fecha_historico_fin.date()}")
        else:
            print(f"--- (obtener_historico_empleados_activos) Rango histórico: Todo el histórico disponible hasta {fecha_historico_fin.date()}")
        print(f"--- (obtener_historico_empleados_activos) Cargo: {cargo}")
        
        # Obtener asignaciones históricas de TODOS los empleados activos del cargo
        if fecha_historico_inicio:
            asignaciones_historicas = AsignacionTurnoHistorica.objects.filter(
                cargo=cargo,
                empleado_id__in=lista_empleados_activos_int,
                fecha__gte=fecha_historico_inicio.date(),
                fecha__lte=fecha_historico_fin.date()
            ).order_by('empleado_id', 'fecha').values(
                'empleado_id', 
                'nombre_empleado', 
                'cargo', 
                'fecha', 
                'turno'
            )
        else:
            # Sin límite de fecha inicial - obtener todo el histórico
            asignaciones_historicas = AsignacionTurnoHistorica.objects.filter(
                cargo=cargo,
                empleado_id__in=lista_empleados_activos_int,
                fecha__lte=fecha_historico_fin.date()
            ).order_by('empleado_id', 'fecha').values(
                'empleado_id', 
                'nombre_empleado', 
                'cargo', 
                'fecha', 
                'turno'
            )
        
        # Convertir a lista
        asignaciones_historicas_list = list(asignaciones_historicas)
        
        print(f"--- (obtener_historico_empleados_activos) Asignaciones históricas encontradas: {len(asignaciones_historicas_list)}")
        
        # Convertir a DataFrame si hay datos
        if asignaciones_historicas_list:
            df_historico = pd.DataFrame(asignaciones_historicas_list)
            # Convertir fecha a datetime
            df_historico['fecha'] = pd.to_datetime(df_historico['fecha'])
            # Convertir empleado_id a int
            df_historico['empleado_id'] = df_historico['empleado_id'].astype(int)
            
            print(f"--- (obtener_historico_empleados_activos) DataFrame histórico creado con {len(df_historico)} registros")
            print(f"--- (obtener_historico_empleados_activos) Columnas: {list(df_historico.columns)}")
            print(f"--- (obtener_historico_empleados_activos) Rango de fechas en histórico: {df_historico['fecha'].min()} a {df_historico['fecha'].max()}")
            print(f"--- (obtener_historico_empleados_activos) Empleados únicos en histórico: {df_historico['empleado_id'].nunique()}")
            print(f"--- (obtener_historico_empleados_activos) Empleados activos del cargo: {len(lista_empleados_activos_int)}")
            print(f"--- (obtener_historico_empleados_activos) Empleados con histórico: {df_historico['empleado_id'].nunique()}")
            
            return df_historico
        else:
            print("--- (obtener_historico_empleados_activos) No se encontraron asignaciones históricas para los empleados activos del cargo")
            return pd.DataFrame(columns=['empleado_id', 'nombre_empleado', 'cargo', 'fecha', 'turno'])
            
    except Exception as e:
        print(f"--- (obtener_historico_empleados_activos) ERROR al obtener histórico: {str(e)}")
        import traceback
        print(f"--- (obtener_historico_empleados_activos) Traceback: {traceback.format_exc()}")
        return pd.DataFrame(columns=['empleado_id', 'nombre_empleado', 'cargo', 'fecha', 'turno'])


def calcular_escenario_periodo(
    fecha_inicio: str,
    cargo: str,
    dias_festivos: list = None,
    asignaciones_periodo_anterior: list = None
) -> dict:
    """
    Calcula el escenario del período a calcular basándose en el tipo de día histórico y el primer día del nuevo período.
    
    Los escenarios posibles son:
    1. De especial a regular: El último día histórico es especial y el primer día del nuevo período es regular
    2. De regular a regular: El último día histórico es regular y el primer día del nuevo período es regular
    3. De regular a especial: El último día histórico es regular y el primer día del nuevo período es especial
    4. De especial a especial: El último día histórico es especial y el primer día del nuevo período es especial
    
    Args:
        fecha_inicio (str): Fecha de inicio del nuevo período en formato 'YYYY-MM-DD'
        cargo (str): Cargo/especialidad para consultar la base de datos si no hay período anterior
        dias_festivos (list, optional): Lista de fechas festivas en formato 'YYYY-MM-DD'. 
                                       Un día es especial si es sábado, domingo o festivo. Defaults to None.
        asignaciones_periodo_anterior (list, optional): Lista de asignaciones del período anterior.
                                                        Cada asignación debe ser un diccionario con
                                                        al menos la clave 'fecha' en formato 'YYYY-MM-DD'.
                                                        Defaults to None.
    
    Returns:
        dict: Diccionario con la siguiente estructura:
            {
                'escenario': int (1-4) o None si no hay histórico,
                'descripcion': str,  # Descripción del escenario
                'ultimo_dia_historico': {
                    'fecha': str,  # Fecha en formato 'YYYY-MM-DD'
                    'es_especial': bool  # True si es especial (sábado, domingo o festivo)
                } o None,
                'primer_dia_nueva': {
                    'fecha': str,  # Fecha en formato 'YYYY-MM-DD'
                    'es_especial': bool  # True si es especial (sábado, domingo o festivo)
                }
            }
    
    Example:
        >>> resultado = calcular_escenario_periodo(
        ...     fecha_inicio="2025-09-01",
        ...     cargo="Enfermería",
        ...     dias_festivos=["2025-09-15"],
        ...     asignaciones_periodo_anterior=[
        ...         {'fecha': '2025-08-30', 'empleado_id': 1, 'turno': 'M'},
        ...         {'fecha': '2025-08-31', 'empleado_id': 1, 'turno': 'T'}
        ...     ]
        ... )
        >>> print(f"Escenario: {resultado['escenario']}")
        >>> print(f"Descripción: {resultado['descripcion']}")
        Escenario: 2
        Descripción: De regular a regular
    
    Note:
        - Un día es "especial" si es sábado, domingo o festivo (está en dias_festivos)
        - Un día es "regular" si es lunes a viernes y no es festivo
        - Si no hay histórico (último día histórico), el escenario será None
        - La función busca el último día histórico primero en asignaciones_periodo_anterior,
          y si no existe, consulta la base de datos AsignacionTurnoHistorica
    """
    print("\n" + "="*80)
    print("=== (calcular_escenario_periodo) Calculando escenario del período ===")
    print("="*80 + "\n")
    print(f"--- (calcular_escenario_periodo) Fecha inicio: {fecha_inicio}")
    print(f"--- (calcular_escenario_periodo) Cargo: {cargo}")
    print(f"--- (calcular_escenario_periodo) Días festivos proporcionados: {len(dias_festivos) if dias_festivos else 0}")
    print(f"--- (calcular_escenario_periodo) Asignaciones período anterior: {len(asignaciones_periodo_anterior) if asignaciones_periodo_anterior else 0}")
    
    # Obtener tipo del primer día del nuevo período
    primer_dia_nueva = obtener_tipo_primer_dia(fecha_inicio, dias_festivos)
    primer_es_especial = primer_dia_nueva['es_especial']
    
    print(f"--- (calcular_escenario_periodo) Primer día nuevo período: {primer_dia_nueva['fecha']} ({'Especial' if primer_es_especial else 'Regular'})")
    
    # Determinar último día histórico (fecha máxima del período anterior)
    ultimo_dia_historico = None
    fecha_inicio_dt = datetime.strptime(fecha_inicio, '%Y-%m-%d')
    
    # Prioridad 1: Buscar en asignaciones_periodo_anterior
    if asignaciones_periodo_anterior:
        print("--- (calcular_escenario_periodo) Buscando último día histórico en asignaciones_periodo_anterior...")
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
            es_especial_ultimo = es_dia_especial(fecha_max_str, dias_festivos)
            ultimo_dia_historico = {
                'fecha': fecha_max_str,
                'es_especial': es_especial_ultimo
            }
            print(f"--- (calcular_escenario_periodo) Último día histórico encontrado en período anterior: {fecha_max_str} ({'Especial' if es_especial_ultimo else 'Regular'})")
    
    # Prioridad 2: Si no hay período anterior, consultar base de datos
    if not ultimo_dia_historico:
        print("--- (calcular_escenario_periodo) Buscando último día histórico en base de datos...")
        try:
            asignaciones_historicas = AsignacionTurnoHistorica.objects.filter(
                cargo=cargo,
                fecha__lt=fecha_inicio_dt.date()
            ).order_by('-fecha')[:1]
            
            if asignaciones_historicas.exists():
                asignacion = asignaciones_historicas[0]
                fecha_str = asignacion.fecha.strftime('%Y-%m-%d')
                es_especial_ultimo = es_dia_especial(fecha_str, dias_festivos)
                ultimo_dia_historico = {
                    'fecha': fecha_str,
                    'es_especial': es_especial_ultimo
                }
                print(f"--- (calcular_escenario_periodo) Último día histórico encontrado en BD: {fecha_str} ({'Especial' if es_especial_ultimo else 'Regular'})")
            else:
                print("--- (calcular_escenario_periodo) No se encontraron asignaciones históricas en la base de datos")
        except Exception as e:
            print(f"--- (calcular_escenario_periodo) Error consultando BD: {e}")
    
    # Si no hay histórico, no hay escenario
    if not ultimo_dia_historico:
        print("--- (calcular_escenario_periodo) ⚠️ No se encontró histórico, no se puede determinar escenario")
        return {
            'escenario': None,
            'descripcion': 'Sin histórico disponible',
            'ultimo_dia_historico': None,
            'primer_dia_nueva': primer_dia_nueva
        }
    
    ultimo_es_especial = ultimo_dia_historico['es_especial']
    
    # Determinar escenario según la combinación de tipos de días
    # Escenario 1: De especial a regular
    if ultimo_es_especial and not primer_es_especial:
        escenario = 1
        descripcion = "De especial a regular"
    # Escenario 2: De regular a regular
    elif not ultimo_es_especial and not primer_es_especial:
        escenario = 2
        descripcion = "De regular a regular"
    # Escenario 3: De regular a especial
    elif not ultimo_es_especial and primer_es_especial:
        escenario = 3
        descripcion = "De regular a especial"
    # Escenario 4: De especial a especial
    else:  # ultimo_es_especial and primer_es_especial
        escenario = 4
        descripcion = "De especial a especial"
    
    print(f"--- (calcular_escenario_periodo) ✅ Escenario determinado: {escenario} - {descripcion}")
    print(f"--- (calcular_escenario_periodo) Último día histórico: {ultimo_dia_historico['fecha']} ({'Especial' if ultimo_es_especial else 'Regular'})")
    print(f"--- (calcular_escenario_periodo) Primer día nuevo período: {primer_dia_nueva['fecha']} ({'Especial' if primer_es_especial else 'Regular'})")
    
    return {
        'escenario': escenario,
        'descripcion': descripcion,
        'ultimo_dia_historico': ultimo_dia_historico,
        'primer_dia_nueva': primer_dia_nueva
    }



