from django.shortcuts import render  # pyright: ignore[reportMissingImports]
from django.http import JsonResponse, FileResponse, HttpResponse  # pyright: ignore[reportMissingImports]
from django.db.models import Q  # pyright: ignore[reportMissingImports]
from django.db.models.expressions import RawSQL  # pyright: ignore[reportMissingImports]
from sqlalchemy import create_engine  # pyright: ignore[reportMissingImports]
import os
import re
import pandas as pd  # pyright: ignore[reportMissingImports]
from dotenv import load_dotenv  # pyright: ignore[reportMissingImports]
import json
from datetime import datetime, timedelta
from .generar_mallla_utils import validar_archivo_excel, calcular_periodos_por_cargo, cargar_horarios_turnos, Logger, set_logger, asignar_turnos_finesemana, calcular_scoring_finesemana, es_dia_especial, cargar_turnos_info
from .rotacion_utils import mapear_turnos_a_jornadas, ciclo_rotacion_patron, normalizar_jornada
from .historico_utils import procesar_historico_por_semana, obtener_historico_empleados_activos, calcular_escenario_periodo
from .calculo_malla import calcular_malla_turnos
from .models import AsignacionTurnoHistorica, MallaTurnosHistorica, Empleado
import tempfile
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

load_dotenv()

def obtener_datos_iniciales():
    """Función helper para cargar datos iniciales del formulario"""
    sql_key = os.getenv('SQL_KEY')
    url = f'postgresql://daniel.cardenas:{sql_key}@10.0.22.78:5432/GRMDW'
    engine = create_engine(url, connect_args={'client_encoding': 'utf8'})

    # Consulta para obtener días festivos
    query_festivos = '''
    SELECT 
        "Date",
        "IsHoliday",
        "DayName"
    FROM public."DimDate"
    WHERE "IsHoliday" = 1 AND "Date" >= '2025-01-01' AND "DayName" != 'domingo'
    ORDER BY "Date";
    '''
    
    df_festivos = pd.read_sql_query(query_festivos, con=engine)
    
    # Extraer solo las fechas en una lista y convertir a formato string
    if not df_festivos.empty:
        df_festivos['Date'] = pd.to_datetime(df_festivos['Date'])
        dias_festivos = df_festivos['Date'].dt.strftime('%Y-%m-%d').tolist()
    else:
        dias_festivos = []

    # Cargar el JSON de especialidades
    json_path = os.path.join(os.path.dirname(__file__), 'data', 'cargos.json')
    with open(json_path, 'r', encoding='utf-8') as f:
        especialidades_data = json.load(f)

    tabla_grupos = []	
    for cargo in especialidades_data:
        cantidad_especialidades = len(especialidades_data[cargo])
        tabla_grupos.append({
            'Grupo': cargo,
            'cantidad_especialidades': cantidad_especialidades,
            'cantidad_personal': 0
        })

    # Extraer todos los cargos del JSON para buscar solo esos en la BD
    todos_los_cargos = []
    for grupo, especialidades in especialidades_data.items():
        for esp in especialidades:
            todos_los_cargos.append(esp['Especialidad'])
    
    # Consultar la base de datos turnero_db usando el modelo Empleado
    # Obtener conteo de personal por cargo
    conteo_personal = {}
    for cargo_nombre in todos_los_cargos:
        # Intentar primero con comparación exacta
        count_exact = Empleado.objects.filter(cargo=cargo_nombre).count()
        
        if count_exact == 0:
            # Si no encuentra, intentar con búsqueda case-insensitive
            count_iexact = Empleado.objects.filter(cargo__iexact=cargo_nombre).count()
            conteo_personal[cargo_nombre] = count_iexact
        else:
            conteo_personal[cargo_nombre] = count_exact
    
    # Si no se encontró ningún empleado, mostrar todos los cargos disponibles para depuración
    total_encontrado = sum(conteo_personal.values())
    if total_encontrado == 0:
        print("\n⚠️ NO SE ENCONTRÓ NINGÚN EMPLEADO")
        print("=== DEBUG: CARGOS DISPONIBLES EN LA BASE DE DATOS ===")
        cargos_disponibles = Empleado.objects.values_list('cargo', flat=True).distinct()[:50]
        print(f"Total de cargos únicos en BD: {Empleado.objects.values('cargo').distinct().count()}")
        print(f"Primeros 50 cargos disponibles:")
        for i, cargo_db in enumerate(cargos_disponibles, 1):
            print(f"  {i}. {repr(cargo_db)}")
        
        # Mostrar grupos disponibles
        grupos_disponibles = Empleado.objects.values_list('grupo', flat=True).distinct()
        print(f"\nGrupos disponibles en BD: {list(grupos_disponibles)}")
        
        # Mostrar total de empleados
        total_empleados = Empleado.objects.count()
        print(f"Total de empleados en BD: {total_empleados}")
    
    # Actualizar la tabla_grupos con el total de personal por grupo
    for grupo_item in tabla_grupos:
        grupo_nombre = grupo_item['Grupo']
        total_personal = 0
        
        # Sumar el personal de todas las especialidades del grupo
        for esp in especialidades_data[grupo_nombre]:
            cargo_nombre = esp['Especialidad']
            total_personal += conteo_personal.get(cargo_nombre, 0)
        
        grupo_item['cantidad_personal'] = total_personal
    
    # Calcular totales generales
    total_especialidades = sum(item['cantidad_especialidades'] for item in tabla_grupos)
    total_personal = sum(item['cantidad_personal'] for item in tabla_grupos)
    
    return {
        'dias_festivos': dias_festivos,
        'tabla_grupos': tabla_grupos,
        'total_especialidades': total_especialidades,
        'total_personal': total_personal,
        'engine': engine,
        'especialidades_data': especialidades_data
    }

# Create your views here.
def MyView(request):
    if request.method == 'POST':
        # Procesar el formulario
        return procesar_distribucion(request)
    
    # GET - Mostrar formulario con datos iniciales
    datos = obtener_datos_iniciales()
    
    # Obtener información de mallas históricas activas
    mallas_historicas = MallaTurnosHistorica.objects.filter(activa=True).order_by('-fecha_creacion')
    
    context = {
        'dias_festivos': datos['dias_festivos'],
        'tabla_grupos': datos['tabla_grupos'],
        'total_especialidades': datos['total_especialidades'],
        'total_personal': datos['total_personal'],
        'mostrar_formulario': True,
        'mallas_historicas': mallas_historicas
    }
    return render(request, 'asignador_turnos/index.html', context)

def procesar_distribucion(request):
    """Procesa el formulario y muestra la distribución de personal"""
    # Obtener datos del formulario
    grupos_seleccionados = request.POST.getlist('grupos')
    fecha_inicio = request.POST.get('fecha_inicio')
    fecha_fin = request.POST.get('fecha_fin')
    
    # Obtener archivos subidos
    archivo_vacaciones = request.FILES.get('archivo_vacaciones', None)
    archivo_incapacidades = request.FILES.get('archivo_incapacidades', None)
    archivo_licencias = request.FILES.get('archivo_licencias', None)
    
    # Validar archivos si fueron subidos
    errores_validacion = []
    
    if archivo_vacaciones:
        es_valido, mensaje = validar_archivo_excel(archivo_vacaciones, 'vacaciones')
        if not es_valido:
            errores_validacion.append(f'Archivo de Vacaciones: {mensaje}')
            # Resetear el archivo para permitir reintentar
            archivo_vacaciones = None
    
    if archivo_incapacidades:
        es_valido, mensaje = validar_archivo_excel(archivo_incapacidades, 'incapacidades')
        if not es_valido:
            errores_validacion.append(f'Archivo de Incapacidades: {mensaje}')
            # Resetear el archivo para permitir reintentar
            archivo_incapacidades = None
    
    if archivo_licencias:
        es_valido, mensaje = validar_archivo_excel(archivo_licencias, 'licencias')
        if not es_valido:
            errores_validacion.append(f'Archivo de Licencias: {mensaje}')
            # Resetear el archivo para permitir reintentar
            archivo_licencias = None
    
    # Si hay errores de validación, mostrar el formulario con los errores
    if errores_validacion:
        datos = obtener_datos_iniciales()
        context = {
            'dias_festivos': datos['dias_festivos'],
            'tabla_grupos': datos['tabla_grupos'],
            'total_especialidades': datos['total_especialidades'],
            'total_personal': datos['total_personal'],
            'mostrar_formulario': True,
            'errores_validacion': errores_validacion,
            'grupos_seleccionados': grupos_seleccionados,
            'fecha_inicio': fecha_inicio,
            'fecha_fin': fecha_fin
        }
        return render(request, 'asignador_turnos/index.html', context)
    
    # Los períodos ahora se calcularán por cargo específico, no globalmente
    # Mantener los archivos disponibles para calcular períodos por cargo
    
    # Conectar a la base de datos
    sql_key = os.getenv('SQL_KEY')
    url = f'postgresql://daniel.cardenas:{sql_key}@10.0.22.11:5432/GRMDW'
    engine = create_engine(url, connect_args={'client_encoding': 'utf8'})
    
    # Obtener días festivos para calcular fechas especiales
    query_festivos = '''
    SELECT 
        "Date",
        "IsHoliday",
        "DayName"
    FROM public."DimDate"
    WHERE "IsHoliday" = 1 AND "Date" >= '2025-01-01' AND "DayName" != 'domingo'
    ORDER BY "Date";
    '''
    df_festivos = pd.read_sql_query(query_festivos, con=engine)
    
    # Extraer solo las fechas en una lista y convertir a formato string
    if not df_festivos.empty:
        df_festivos['Date'] = pd.to_datetime(df_festivos['Date'])
        dias_festivos = df_festivos['Date'].dt.strftime('%Y-%m-%d').tolist()
    else:
        dias_festivos = []
    
    # Cargar el JSON de especialidades
    json_path = os.path.join(os.path.dirname(__file__), 'data', 'cargos.json')
    with open(json_path, 'r', encoding='utf-8') as f:
        especialidades_data = json.load(f)
    
    # Ruta al archivo de turnos
    excel_path = os.path.join(os.path.dirname(__file__), 'data', 'turnos.xlsx')
    
    # Determinar qué grupos procesar
    if 'Todos' in grupos_seleccionados:
        grupos_a_procesar = list(especialidades_data.keys())
    else:
        grupos_a_procesar = grupos_seleccionados
    
    # Construir la distribución por grupo y especialidad
    distribucion_por_grupo = []
    
    for grupo in grupos_a_procesar:
        if grupo not in especialidades_data:
            continue
        
        # Normalizar nombre del grupo (Programación vs Programacion)
        if grupo == 'Programación':
            grupo_normalizado = 'Programacion'
        elif grupo and grupo.lower() == 'its':
            grupo_normalizado = 'ITS'
        else:
            grupo_normalizado = grupo
        
        # Cargar turnos del grupo desde Excel
        turnos_del_grupo = []
        try:
            df_turnos = pd.read_excel(excel_path, sheet_name=grupo)
            # Convertir a dict y luego a JSON string para el template
            turnos_list = df_turnos[['Turno', 'Inicio', 'Fin', 'Jornada']].to_dict('records')
            # Convertir los valores a string para evitar problemas con tipos de pandas
            for turno in turnos_list:
                turno['Inicio'] = str(turno['Inicio'])
                turno['Fin'] = str(turno['Fin'])
                turno['Turno'] = str(turno['Turno'])
                turno['Jornada'] = str(turno['Jornada'])
            turnos_del_grupo = turnos_list
        except Exception as e:
            print(f"Error cargando turnos para {grupo}: {e}")
            turnos_del_grupo = []
        
        # Construir especialidades del grupo
        especialidades_del_grupo = []
        
        for especialidad_obj in especialidades_data[grupo]:
            nombre_especialidad = especialidad_obj['Especialidad']
            
            # Consultar cantidad de personal de esta especialidad usando el modelo Empleado
            # Intentar primero con comparación exacta
            empleados_queryset = Empleado.objects.filter(cargo=nombre_especialidad)
            total_personal = empleados_queryset.count()
            
            # Si no se encontraron, intentar con búsqueda case-insensitive
            if total_personal == 0:
                empleados_queryset = Empleado.objects.filter(cargo__iexact=nombre_especialidad)
                total_personal = empleados_queryset.count()
            
            # Obtener IDs de empleados de esta especialidad
            ids_empleados_especialidad = set()
            if total_personal > 0:
                ids_empleados_especialidad = set(
                    empleados_queryset.values_list('cod_empleado', flat=True)
                )
                # Convertir a strings y limpiar espacios
                ids_empleados_especialidad = {str(emp).strip() for emp in ids_empleados_especialidad}
            else:
                print(f"  ⚠️ No se encontraron empleados para '{nombre_especialidad}'")
                # Mostrar cargos similares para depuración
                cargos_similares = Empleado.objects.filter(
                    grupo=grupo_normalizado
                ).values_list('cargo', flat=True).distinct()[:10]
                print(f"  - Cargos disponibles en grupo '{grupo_normalizado}': {list(cargos_similares)}")
            
            # Calcular períodos específicos para este cargo
            periodos_cargo = calcular_periodos_por_cargo(
                archivo_vacaciones,
                archivo_incapacidades,
                archivo_licencias,
                fecha_inicio,
                fecha_fin,
                ids_empleados_especialidad
            )
            
            # Procesar períodos y agregar información adicional
            periodos_con_personal = []
            for periodo in periodos_cargo:
                empleados_fuera_especialidad = periodo['empleados_fuera']
                personal_disponible = max(0, total_personal - empleados_fuera_especialidad)
                
                # Calcular fechas de sábados, domingos y festivos en este período
                fecha_inicio_periodo = datetime.strptime(periodo['fecha_inicio'], '%Y-%m-%d').date()
                fecha_fin_periodo = datetime.strptime(periodo['fecha_fin'], '%Y-%m-%d').date()
                
                fechas_especiales = []
                fecha_actual = fecha_inicio_periodo
                
                while fecha_actual <= fecha_fin_periodo:
                    fecha_str = fecha_actual.strftime('%Y-%m-%d')
                    dia_semana = fecha_actual.weekday()  # 0=Lunes, 6=Domingo
                    
                    # Verificar si es festivo
                    es_festivo = fecha_str in dias_festivos
                    es_sabado = dia_semana == 5  # 5 = Sábado
                    es_domingo = dia_semana == 6  # 6 = Domingo
                    
                    if es_festivo:
                        fechas_especiales.append({
                            'fecha': fecha_str,
                            'tipo': 'festivo',
                            'nombre': 'Festivo'
                        })
                    elif es_domingo:
                        fechas_especiales.append({
                            'fecha': fecha_str,
                            'tipo': 'domingo',
                            'nombre': 'Domingo'
                        })
                    elif es_sabado:
                        fechas_especiales.append({
                            'fecha': fecha_str,
                            'tipo': 'sabado',
                            'nombre': 'Sábado'
                        })
                    
                    fecha_actual += timedelta(days=1)
                
                periodo_especialidad = {
                    'fecha_inicio': periodo['fecha_inicio'],
                    'fecha_fin': periodo['fecha_fin'],
                    'empleados_fuera': empleados_fuera_especialidad,
                    'personal_disponible': personal_disponible,
                    'ids_empleados_fuera': periodo['ids_empleados_fuera'],
                    'info_empleados_fuera': periodo['info_empleados_fuera'],
                    'fechas_especiales': fechas_especiales
                }
                periodos_con_personal.append(periodo_especialidad)
            
            especialidades_del_grupo.append({
                'nombre': nombre_especialidad,
                'total_personal': total_personal,
                'periodos': periodos_con_personal,
                'asignaciones': {}
            })
        
        distribucion_por_grupo.append({
            'nombre_grupo': grupo,
            'turnos': turnos_del_grupo,
            'turnos_json': json.dumps(turnos_del_grupo),  # JSON string para JavaScript
            'especialidades': especialidades_del_grupo
        })
    
    # Obtener días festivos para el calendario
    query_festivos = '''
    SELECT 
        "Date",
        "IsHoliday",
        "DayName"
    FROM public."DimDate"
    WHERE "IsHoliday" = 1 AND "Date" >= '2025-01-01' AND "DayName" != 'domingo'
    ORDER BY "Date";
    '''
    df_festivos = pd.read_sql_query(query_festivos, con=engine)
    
    # Extraer solo las fechas en una lista y convertir a formato string
    if not df_festivos.empty:
        df_festivos['Date'] = pd.to_datetime(df_festivos['Date'])
        dias_festivos = df_festivos['Date'].dt.strftime('%Y-%m-%d').tolist()
    else:
        dias_festivos = []
    
    # Preparar información de archivos cargados
    archivos_cargados = []
    if archivo_vacaciones:
        archivos_cargados.append('Vacaciones')
    if archivo_incapacidades:
        archivos_cargados.append('Incapacidades')
    if archivo_licencias:
        archivos_cargados.append('Licencias')
    
    # Preparar contexto para el template
    context = {
        'mostrar_resultados': True,
        'grupos_seleccionados': grupos_a_procesar,
        'fecha_inicio': fecha_inicio,
        'fecha_fin': fecha_fin,
        'incluir_vacaciones': archivo_vacaciones is not None,
        'incluir_incapacidades': archivo_incapacidades is not None,
        'incluir_licencias': archivo_licencias is not None,
        'archivos_cargados': archivos_cargados,
        'distribucion_por_grupo': distribucion_por_grupo,
        'dias_festivos': dias_festivos
    }
    
    return render(request, 'asignador_turnos/index.html', context)

def obtener_turnos(request):
    grupo = request.GET.get('grupo', '')
    
    if not grupo:
        return JsonResponse({'error': 'Grupo no especificado'}, status=400)
    
    try:
        excel_path = os.path.join(os.path.dirname(__file__), 'data', 'turnos.xlsx')
        df_turnos = pd.read_excel(excel_path, sheet_name=grupo)
        
        # Convertir DataFrame a lista de diccionarios
        turnos_data = df_turnos[['Turno', 'Inicio', 'Fin', 'Jornada']].to_dict('records')
        
        return JsonResponse({'turnos': turnos_data})
    except Exception as e:
        return JsonResponse({'error': str(e)}, status=500)

def descargar_formato_excel(request, tipo):
    """
    Sirve el archivo Excel de plantilla para vacaciones, incapacidades, licencias o restricciones.
    
    Args:
        tipo: 'vacaciones', 'incapacidades', 'licencias' o 'restricciones'
    """
    # Validar el tipo
    if tipo not in ['vacaciones', 'incapacidades', 'licencias', 'restricciones']:
        return JsonResponse({'error': 'Tipo inválido'}, status=400)
    
    # Ruta al archivo de plantilla
    base_dir = os.path.dirname(os.path.abspath(__file__))
    data_dir = os.path.join(base_dir, 'data')
    nombre_archivo = f'plantilla_{tipo}.xlsx'
    ruta_archivo = os.path.join(data_dir, nombre_archivo)
    
    # Verificar que el archivo existe
    if not os.path.exists(ruta_archivo):
        return JsonResponse({'error': 'Archivo de plantilla no encontrado'}, status=404)
    
    # Servir el archivo
    try:
        archivo = open(ruta_archivo, 'rb')
        response = FileResponse(archivo, content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
        response['Content-Disposition'] = f'attachment; filename="{nombre_archivo}"'
        return response
    except Exception as e:
        return JsonResponse({'error': f'Error al servir el archivo: {str(e)}'}, status=500)

def calcular_rotacion_periodo(request):
    """
    Calcula la secuencia de rotación de turnos por patrón basado en jornadas.
    
    Recibe:
    - grupo: nombre del grupo
    - especialidad: nombre de la especialidad
    - total_empleados: número total de empleados
    - turnos: lista JSON con turnos y cantidades [{"turno": "Turno1", "cantidad": 2, "jornada": "Noche"}, ...]
    
    Retorna:
    - JSON con secuencia, longitud, y mensajes de error si aplica
    """
    if request.method != 'POST':
        return JsonResponse({'error': 'Método no permitido'}, status=405)
    
    try:
        # Obtener datos del request
        data = json.loads(request.body)
        grupo = data.get('grupo', '')
        especialidad = data.get('especialidad', '')
        total_empleados = int(data.get('total_empleados', 0))
        turnos = data.get('turnos', [])
        
        # Validar datos básicos
        if not grupo:
            return JsonResponse({'error': 'Grupo no especificado'}, status=400)
        
        if not especialidad:
            return JsonResponse({'error': 'Especialidad no especificada'}, status=400)
        
        if total_empleados <= 0:
            return JsonResponse({'error': 'El número de empleados debe ser mayor a 0'}, status=400)
        
        if not turnos:
            return JsonResponse({'error': 'No se proporcionaron turnos'}, status=400)
        
        # Cargar información de turnos desde Excel para obtener jornadas
        excel_path = os.path.join(os.path.dirname(__file__), 'data', 'turnos.xlsx')
        
        if not os.path.exists(excel_path):
            return JsonResponse({'error': 'Archivo de turnos no encontrado'}, status=404)
        
        df_turnos_excel = pd.read_excel(excel_path, sheet_name=grupo)
        
        # Crear diccionario de turnos a jornadas
        turnos_info = {}
        for _, row in df_turnos_excel.iterrows():
            turno = str(row.get('Turno', '')).strip()
            jornada = str(row.get('Jornada', '')).strip()
            if turno:
                turnos_info[turno] = jornada
        
        # Si los turnos ya vienen con jornada, usarla; sino buscarla en turnos_info
        turnos_con_jornada = []
        for turno_data in turnos:
            turno = turno_data.get('turno', '')
            cantidad = turno_data.get('cantidad', 0)
            jornada = turno_data.get('jornada', '')
            
            # Si no viene jornada, buscarla en turnos_info
            if not jornada and turno in turnos_info:
                jornada = turnos_info[turno]
            
            if turno and cantidad > 0:
                turnos_con_jornada.append({
                    'turno': turno,
                    'cantidad': cantidad,
                    'jornada': jornada
                })
        
        if not turnos_con_jornada:
            return JsonResponse({'error': 'No hay turnos válidos con cantidad mayor a 0'}, status=400)
        
        # Crear DataFrame con turnos (no jornadas) para que el mapeo se haga al final
        df_turnos = pd.DataFrame([
            {
                'Turno': turno_data['turno'],
                'Cantidad': turno_data['cantidad']
            }
            for turno_data in turnos_con_jornada
        ])
        
        if df_turnos.empty:
            return JsonResponse({'error': 'No se pudo crear el DataFrame de turnos'}, status=400)
        
        # Ejecutar ciclo_rotacion_patron (el mapeo a jornadas se hace al final dentro de la función)
        try:
            longitud_secuencia, secuencia_final, secuencia_madre, secuencia_alternativa, secuencia_madre_alternativa = ciclo_rotacion_patron(
                df_turnos, 
                total_empleados,
                turnos_info  # Pasar el diccionario para mapear al final
            )
            
            # Mapear turnos a jornadas para el reporte (usando la función existente)
            df_jornadas = mapear_turnos_a_jornadas(turnos_con_jornada, turnos_info)
            
            # Construir respuesta base
            respuesta = {
                'success': True,
                'longitud_secuencia': longitud_secuencia,
                'secuencia': secuencia_final,
                'secuencia_madre': secuencia_madre,
                'jornadas_mapeadas': df_jornadas.to_dict('records'),
                'mensaje': f'Secuencia generada exitosamente con longitud {longitud_secuencia}'
            }
            
            # Solo incluir secuencia alternativa si es diferente (no es None)
            if secuencia_alternativa is not None:
                respuesta['secuencia_alternativa'] = secuencia_alternativa
                respuesta['secuencia_madre_alternativa'] = secuencia_madre_alternativa
                respuesta['mensaje'] += ' (secuencia alternativa disponible)'
            
            return JsonResponse(respuesta)
        
        except ValueError as e:
            return JsonResponse({
                'success': False,
                'error': str(e)
            }, status=400)
        
    except json.JSONDecodeError:
        return JsonResponse({'error': 'Error al decodificar JSON'}, status=400)
    except Exception as e:
        return JsonResponse({'error': f'Error interno: {str(e)}'}, status=500)


def consultar_asignaciones(request):
    """
    Consulta asignaciones históricas de turnos desde la base de datos.
    Permite filtrar por grupo, cargo, empleado, fechas y turno.
    """
    if request.method != 'POST':
        return JsonResponse({'error': 'Método no permitido'}, status=405)
    
    try:
        data = json.loads(request.body)
        
        # Construir query base
        query = Q()
        
        # 1. Filtrar por grupo
        if data.get('grupo'):
            grupo = data['grupo'].strip()
            # Normalizar nombres de grupos
            if grupo == 'Programación':
                grupo_normalizado = 'Programacion'
            elif grupo.lower() == 'its':
                grupo_normalizado = 'ITS'
            else:
                grupo_normalizado = grupo
            
            query &= Q(malla__grupo__iexact=grupo_normalizado)
        
        # 2. Preparar normalización de cargo (se aplicará después con annotate)
        cargo_normalizado_sql = None
        if data.get('cargo'):
            cargo_original = data['cargo']
            # Normalizar espacios múltiples a uno solo
            cargo_normalizado = ' '.join(cargo_original.strip().split())
            # Normalizar para SQL: minúsculas y trim
            cargo_normalizado_sql = cargo_normalizado.lower().strip()
        
        # 3. Otros filtros
        if data.get('id_empleado'):
            try:
                empleado_id = int(data['id_empleado'])
                query &= Q(empleado_id=empleado_id)
            except ValueError:
                pass
        
        if data.get('nombre_empleado'):
            query &= Q(nombre_empleado__icontains=data['nombre_empleado'])
        
        if data.get('fecha_inicio'):
            query &= Q(fecha__gte=data['fecha_inicio'])
        
        if data.get('fecha_fin'):
            query &= Q(fecha__lte=data['fecha_fin'])
        
        if data.get('turno'):
            query &= Q(turno=data['turno'])
        
        # 4. Construir queryset base
        queryset = AsignacionTurnoHistorica.objects.filter(query)
        
        # 5. Aplicar normalización SQL para cargo si es necesario
        if cargo_normalizado_sql:
            # Annotate con normalización SQL que maneja TODOS los tipos de espacios Unicode
            # Usamos translate() para reemplazar caracteres Unicode específicos y luego regexp_replace
            # Esto maneja: espacios no separables (U+00A0), espacios de ancho variable (U+2000-200B), etc.
            queryset = queryset.annotate(
                cargo_normalizado=RawSQL(
                    """
                    regexp_replace(
                        translate(
                            regexp_replace(trim(lower(cargo)), '\\s+', ' ', 'g'),
                            U&'\\00A0\\2000\\2001\\2002\\2003\\2004\\2005\\2006\\2007\\2008\\2009\\200A\\200B\\2028\\2029\\3000',
                            '                '
                        ),
                        ' +', ' ', 'g'
                    )
                    """,
                    []
                )
            ).filter(cargo_normalizado=cargo_normalizado_sql)
        
        # 6. Obtener conteo total
        total_count = queryset.count()
        
        # 7. Obtener resultados limitados
        limit = 5000
        asignaciones = queryset.select_related('malla').order_by('empleado_id', 'fecha')[:limit]
        
        # 8. Transformar datos de formato largo a formato ancho (pivotar)
        empleados_dict = {}
        fechas_set = set()
        
        for a in asignaciones:
            empleado_key = f"{a.empleado_id}_{a.nombre_empleado}_{a.cargo}_{a.malla.grupo}"
            
            if empleado_key not in empleados_dict:
                empleados_dict[empleado_key] = {
                    'empleado_id': str(a.empleado_id),
                    'nombre_empleado': a.nombre_empleado,
                    'cargo': a.cargo,
                    'grupo': a.malla.grupo,
                    'turnos': {}
                }
            
            fecha_str = a.fecha.strftime('%Y-%m-%d')
            empleados_dict[empleado_key]['turnos'][fecha_str] = a.turno
            fechas_set.add(fecha_str)
        
        # 9. Ordenar fechas y construir resultados
        fechas_ordenadas = sorted(fechas_set)
        results = []
        for empleado_key, empleado_data in empleados_dict.items():
            row = {
                'empleado_id': empleado_data['empleado_id'],
                'nombre_empleado': empleado_data['nombre_empleado'],
                'cargo': empleado_data['cargo'],
                'grupo': empleado_data['grupo'],
                'fechas': {}
            }
            for fecha in fechas_ordenadas:
                row['fechas'][fecha] = empleado_data['turnos'].get(fecha, None)
            results.append(row)
        
        # 10. Preparar respuesta
        has_more = total_count > limit
        returned_count = len(results)
        
        response_data = {
            'success': True,
            'count': returned_count,
            'total_count': total_count,
            'has_more': has_more,
            'limit': limit,
            'fechas': fechas_ordenadas,
            'results': results
        }
        
        # 11. Agregar información de depuración si no hay resultados
        if total_count == 0 and (data.get('grupo') or data.get('cargo')):
            grupo_busqueda = data.get('grupo', '')
            if grupo_busqueda == 'Programación':
                grupo_busqueda = 'Programacion'
            elif grupo_busqueda and grupo_busqueda.lower() == 'its':
                grupo_busqueda = 'ITS'
            
            cargos_disponibles = []
            if grupo_busqueda:
                cargos_raw = AsignacionTurnoHistorica.objects.filter(
                    malla__grupo__iexact=grupo_busqueda
                ).values_list('cargo', flat=True).distinct()[:50]
                
                cargos_disponibles = sorted(list(cargos_raw))
            
            grupos_disponibles = sorted(list(set(
                AsignacionTurnoHistorica.objects.values_list('malla__grupo', flat=True).distinct()
            )))
            
            response_data['debug_info'] = {
                'grupo_buscado': data.get('grupo'),
                'cargo_buscado': data.get('cargo'),
                'cargo_normalizado_sql': cargo_normalizado_sql,
                'cargos_disponibles_en_grupo': cargos_disponibles,
                'grupos_disponibles': grupos_disponibles
            }
        
        return JsonResponse(response_data)
    
    except Exception as e:
        return JsonResponse({'error': str(e)}, status=500)


def obtener_opciones_empleados(request):
    """
    Obtiene las opciones de IDs y nombres de empleados para autocompletado.
    Consulta la base de datos turnero_db, tabla Empleados y filtra por grupo y cargo.
    """
    if request.method != 'POST':
        return JsonResponse({'error': 'Método no permitido'}, status=405)
    
    try:
        data = json.loads(request.body)
        grupo = data.get('grupo', '')
        cargo = data.get('cargo', '')
        
        # Cargar el JSON de especialidades para mapear grupos a cargos
        json_path = os.path.join(os.path.dirname(__file__), 'data', 'cargos.json')
        with open(json_path, 'r', encoding='utf-8') as f:
            especialidades_data = json.load(f)
        
        # Si hay grupo, obtener los cargos de ese grupo
        # Normalizar nombre del grupo (Programación vs Programacion, ITS, etc.)
        grupo_normalizado = grupo
        if grupo == 'Programación':
            grupo_normalizado = 'Programacion'
        
        print(f"[obtener_opciones_empleados] Grupo recibido: '{grupo}', Normalizado: '{grupo_normalizado}'")
        
        cargos_filtro = []
        if grupo:
            if grupo_normalizado in especialidades_data:
                cargos_filtro = [esp['Especialidad'] for esp in especialidades_data[grupo_normalizado]]
            else:
                # Si el grupo no existe, no hay resultados
                return JsonResponse({
                    'success': True,
                    'ids': [],
                    'nombres': [],
                    'empleados': [],
                    'cargos': []
                })
        
        # Si hay cargo específico, filtrar por ese cargo
        if cargo:
            if cargos_filtro and cargo not in cargos_filtro:
                # El cargo no pertenece al grupo seleccionado
                return JsonResponse({
                    'success': True,
                    'ids': [],
                    'nombres': [],
                    'empleados': [],
                    'cargos': []
                })
            cargos_filtro = [cargo]
        
        # Si no hay grupo ni cargo, no mostrar nada (requiere al menos un filtro)
        if not grupo and not cargo:
            return JsonResponse({
                'success': True,
                'ids': [],
                'nombres': [],
                'empleados': [],
                'cargos': []
            })
        
        # Usar el modelo Empleado con ORM
        queryset = Empleado.objects.all()
        
        # Filtrar por cargos si hay cargos para filtrar
        if cargos_filtro:
            queryset = queryset.filter(cargo__in=cargos_filtro)
        
        # Obtener empleados únicos ordenados
        empleados_queryset = queryset.values('cod_empleado', 'nombre_empleado', 'cargo').distinct().order_by('nombre_empleado', 'cod_empleado')
        
        # Convertir a lista de diccionarios
        empleados = []
        
        for emp in empleados_queryset[:200]:  # Limitar a 200 opciones para rendimiento
            id_val = str(emp['cod_empleado']).strip() if emp['cod_empleado'] else ''
            nombre_val = str(emp['nombre_empleado']).strip() if emp['nombre_empleado'] else ''
            cargo_val = str(emp['cargo']).strip() if emp['cargo'] else ''
            
            if id_val and nombre_val:
                empleados.append({
                    'id': id_val,
                    'nombre': nombre_val,
                    'cargo': cargo_val
                })
        
        # Separar en listas para mantener compatibilidad
        ids = [emp['id'] for emp in empleados]
        nombres = [emp['nombre'] for emp in empleados]
        
        # Usar cargos_filtro del JSON en lugar de los cargos de los empleados encontrados
        # Esto asegura que se muestren todos los cargos del grupo, incluso si no hay empleados
        cargos_lista = sorted(cargos_filtro) if cargos_filtro else []
        
        print(f"Grupo: {grupo}, Cargos encontrados: {len(cargos_lista)}, Empleados: {len(empleados)}")
        
        return JsonResponse({
            'success': True,
            'ids': ids,
            'nombres': nombres,
            'empleados': empleados,
            'cargos': cargos_lista
        })
    
    except Exception as e:
        import traceback
        error_trace = traceback.format_exc()
        print(f"Error en obtener_opciones_empleados: {str(e)}")
        print(f"Traceback: {error_trace}")
        return JsonResponse({'error': str(e), 'traceback': error_trace}, status=500)


def generar_malla_turnos(request):
    """
    Genera una malla de turnos para un grupo específico.    
    Parámetros:
    - grupo: Nombre del grupo
    - cargo: Nombre del cargo
    - fecha_inicio: Fecha de inicio
    - fecha_fin: Fecha de fin
    - secuencia: Array de jornadas ordenadas
    - multiplicador: Multiplicador de la secuencia
    - turnos: Array con turno, cantidad, jornada
    - cantidad_semanas: Cantidad de semanas
    """
    # Validar que el método sea POST
    if request.method != 'POST':
        return JsonResponse({'error': 'Método no permitido'}, status=405)
    
    try:
        # ========================================================================
        # NUEVA LÓGICA - RECEPCIÓN DE DATOS
        # ========================================================================
        # Obtener los datos del request
        data = json.loads(request.body)
        
        # Extraer datos del frontend
        fecha_inicio = data.get('fecha_inicio', '')
        fecha_fin = data.get('fecha_fin', '')
        periodo_id = data.get('periodo_id', 1)
        lista_empleados_calcular = data.get('lista_empleados_calcular', [])
        empleados_vac = data.get('empleados_vac', [])
        empleados_inc = data.get('empleados_inc', [])
        empleados_lic = data.get('empleados_lic', [])
        empleados_restricciones = data.get('empleados_restricciones', [])
        secuencia = data.get('secuencia', [])
        multiplicador = data.get('multiplicador', 1)
        cantidad_semanas = data.get('cantidad_semanas', 0)
        grupo = data.get('grupo', '')
        cargo = data.get('cargo', '')  # También puede venir como 'especialidad'
        if not cargo:
            cargo = data.get('especialidad', '')
        asignaciones_periodo_anterior = data.get('asignaciones_periodo_anterior', None)
        turnos = data.get('turnos', [])
        turnos_finesemana_raw = data.get('turnos_finesemana', {})
        
        # DEBUG: Ver qué está llegando del frontend
        print("\n--- (generar_malla_turnos) DEBUG: turnos_finesemana_raw recibido del frontend:")
        print(f"--- (generar_malla_turnos) DEBUG:   - Tipo: {type(turnos_finesemana_raw)}")
        print(f"--- (generar_malla_turnos) DEBUG:   - Valor: {turnos_finesemana_raw}")
        if isinstance(turnos_finesemana_raw, dict):
            print(f"--- (generar_malla_turnos) DEBUG:   - Keys: {list(turnos_finesemana_raw.keys())}")
            if 'por_fecha' in turnos_finesemana_raw:
                print(f"--- (generar_malla_turnos) DEBUG:   - por_fecha existe: {turnos_finesemana_raw['por_fecha']}")
                if isinstance(turnos_finesemana_raw['por_fecha'], dict):
                    print(f"--- (generar_malla_turnos) DEBUG:   - por_fecha keys: {list(turnos_finesemana_raw['por_fecha'].keys())}")
        
        # El frontend envía turnos_finesemana con estructura {sabado: [], domingo: [], festivo: [], por_fecha: {...}}
        # Necesitamos usar la estructura por_fecha si existe, o construirla desde los arrays
        turnos_finesemana = {}
        if turnos_finesemana_raw:
            # Si tiene 'por_fecha', usar esa estructura directamente
            if 'por_fecha' in turnos_finesemana_raw and turnos_finesemana_raw['por_fecha']:
                turnos_finesemana = turnos_finesemana_raw['por_fecha']
                print("--- (generar_malla_turnos) ✅ Usando estructura por_fecha de turnos_finesemana")
                print(f"--- (generar_malla_turnos) DEBUG: turnos_finesemana procesado tiene keys: {list(turnos_finesemana.keys()) if isinstance(turnos_finesemana, dict) else 'No es dict'}")
            else:
                # Si no tiene por_fecha, intentar usar directamente (puede que ya tenga la estructura correcta)
                if isinstance(turnos_finesemana_raw, dict):
                    # Verificar si tiene la estructura esperada {sabado: {fecha: [...]}, ...}
                    if 'sabado' in turnos_finesemana_raw and isinstance(turnos_finesemana_raw['sabado'], dict):
                        turnos_finesemana = turnos_finesemana_raw
                        print(f"--- (generar_malla_turnos) ✅ Usando estructura directa de turnos_finesemana")
                    else:
                        # Si tiene arrays, construir estructura por fecha (esto requeriría conocer las fechas)
                        print(f"--- (generar_malla_turnos) ⚠️ turnos_finesemana tiene formato de arrays, se necesita estructura por_fecha")
                        turnos_finesemana = {}
        else:
            print(f"--- (generar_malla_turnos) ⚠️ turnos_finesemana_raw está vacío o no se recibió del frontend")
        
        # Mostrar datos recibidos en logs
        print("\n" + "="*80)
        print("=== (generar_malla_turnos) DATOS RECIBIDOS DEL FRONTEND ===")
        print("="*80 + "\n")
        print(f"--- (generar_malla_turnos) Fecha de inicio: {fecha_inicio}")
        print(f"--- (generar_malla_turnos) Fecha de fin: {fecha_fin}")
        print(f"--- (generar_malla_turnos) Período ID: {periodo_id}")
        print(f"--- (generar_malla_turnos) Lista de empleados a calcular: {lista_empleados_calcular}")
        print(f"--- (generar_malla_turnos) Cantidad de empleados a calcular: {len(lista_empleados_calcular)}")
        print(f"--- (generar_malla_turnos) Empleados en vacaciones: {empleados_vac}")
        print(f"--- (generar_malla_turnos) Cantidad de empleados en vacaciones: {len(empleados_vac)}")
        print(f"--- (generar_malla_turnos) Empleados en incapacidades: {empleados_inc}")
        print(f"--- (generar_malla_turnos) Cantidad de empleados en incapacidades: {len(empleados_inc)}")
        print(f"--- (generar_malla_turnos) Empleados en licencias: {empleados_lic}")
        print(f"--- (generar_malla_turnos) Cantidad de empleados en licencias: {len(empleados_lic)}")
        print(f"--- (generar_malla_turnos) Empleados con restricciones: {empleados_restricciones}")
        print(f"--- (generar_malla_turnos) Cantidad de empleados con restricciones: {len(empleados_restricciones)}")
        print(f"--- (generar_malla_turnos) Secuencia: {secuencia}")
        print(f"--- (generar_malla_turnos) Multiplicador: {multiplicador}")
        print(f"--- (generar_malla_turnos) Cantidad de semanas: {cantidad_semanas}")
        print(f"--- (generar_malla_turnos) Grupo: {grupo}")
        print(f"--- (generar_malla_turnos) Cargo/Especialidad: {cargo}")
        print(f"--- (generar_malla_turnos) Turnos recibidos: {turnos}")
        print(f"--- (generar_malla_turnos) Cantidad de turnos: {len(turnos) if turnos else 0}")
        print(f"--- (generar_malla_turnos) turnos_finesemana_raw recibido: {turnos_finesemana_raw}")
        print(f"--- (generar_malla_turnos) turnos_finesemana procesado: {turnos_finesemana}")
        print(f"--- (generar_malla_turnos) turnos_finesemana tipo: {type(turnos_finesemana)}")
        print(f"--- (generar_malla_turnos) turnos_finesemana vacío: {not turnos_finesemana if turnos_finesemana else True}")
        if turnos_finesemana:
            print(f"--- (generar_malla_turnos) turnos_finesemana keys: {list(turnos_finesemana.keys()) if isinstance(turnos_finesemana, dict) else 'No es dict'}")
        print("="*80 + "\n")
        
        # ========================================================================
        # OBTENER DÍAS FESTIVOS
        # ========================================================================
        # Obtener días festivos para calcular el escenario
        datos_iniciales = obtener_datos_iniciales()
        dias_festivos = datos_iniciales.get('dias_festivos', [])
        print(f"--- (generar_malla_turnos) Días festivos obtenidos: {len(dias_festivos)}")
        
        # ========================================================================
        # NORMALIZAR GRUPO Y CARGAR HORARIOS DE TURNOS
        # ========================================================================
        # Normalizar grupo (igual que en código comentado)
        if grupo == 'Programación':
            grupo_normalizado = 'Programacion'
        elif grupo and grupo.lower() == 'its':
            grupo_normalizado = 'ITS'
        else:
            grupo_normalizado = grupo
        
        # Cargar horarios de turnos
        horarios_turnos = {}
        if grupo_normalizado:
            try:
                horarios_turnos = cargar_horarios_turnos(grupo_normalizado)
                print(f"--- (generar_malla_turnos) Horarios de turnos cargados: {len(horarios_turnos)} turnos")
            except Exception as e:
                print(f"--- (generar_malla_turnos) ⚠️ ERROR al cargar horarios de turnos: {str(e)}")
                horarios_turnos = {}
        
        # ========================================================================
        # OBTENER HISTÓRICO DE ASIGNACIONES DE TODOS LOS EMPLEADOS ACTIVOS DEL CARGO
        # ========================================================================
        df_historico = None
        asignaciones_historicas_list = []
        
        df_historico_procesado = None
        
        if cargo and grupo:
            # Usar la longitud de la secuencia (en semanas) que viene del frontend
            # Esta es la misma que se muestra en "Longitud de secuencia: X semanas"
            if cantidad_semanas and cantidad_semanas > 0:
                cantidad_semanas_historico = cantidad_semanas
                print(f"--- (generar_malla_turnos) Usando longitud de secuencia del frontend: {cantidad_semanas_historico} semanas")
            else:
                # Fallback: si no hay cantidad_semanas, usar lógica anterior basada en empleados
                cantidad_empleados = len(lista_empleados_calcular) if lista_empleados_calcular else 0
                if cantidad_empleados > 0:
                    cantidad_semanas_historico = int(cantidad_empleados * 1.5)  # 50% más
                    print(f"--- (generar_malla_turnos) Fallback: Ajustando cantidad_semanas basado en {cantidad_empleados} empleados -> {cantidad_semanas_historico} semanas")
                else:
                    cantidad_semanas_historico = None
                    print(f"--- (generar_malla_turnos) No hay secuencia ni empleados, obteniendo TODO el histórico disponible")
            
            # Usar la función para obtener el histórico
            df_historico = obtener_historico_empleados_activos(
                cargo=cargo,
                fecha_inicio=fecha_inicio,
                cantidad_semanas=cantidad_semanas_historico
            )
            
            # Convertir a lista si hay datos
            if df_historico is not None and not df_historico.empty:
                asignaciones_historicas_list = df_historico.to_dict('records')
                print(f"--- (generar_malla_turnos) Histórico obtenido de BD: {len(asignaciones_historicas_list)} registros")
                
                # Agregar asignaciones del período anterior (del frontend) al histórico
                if asignaciones_periodo_anterior and len(asignaciones_periodo_anterior) > 0:
                    print(f"\n--- (generar_malla_turnos) Agregando asignaciones del período anterior al histórico...")
                    print(f"--- (generar_malla_turnos) Asignaciones del período anterior: {len(asignaciones_periodo_anterior)} registros")
                    
                    # Convertir asignaciones_periodo_anterior a DataFrame
                    asignaciones_periodo_anterior_df = pd.DataFrame(asignaciones_periodo_anterior)
                    
                    # Normalizar columnas si es necesario
                    if 'empleado_id' in asignaciones_periodo_anterior_df.columns:
                        asignaciones_periodo_anterior_df = asignaciones_periodo_anterior_df.rename(columns={'empleado_id': 'empleado_id'})
                    if 'fecha' in asignaciones_periodo_anterior_df.columns:
                        # Convertir fecha a datetime si es string
                        if asignaciones_periodo_anterior_df['fecha'].dtype == 'object':
                            asignaciones_periodo_anterior_df['fecha'] = pd.to_datetime(asignaciones_periodo_anterior_df['fecha'])
                    
                    # Asegurar que tenga las columnas necesarias
                    columnas_requeridas = ['empleado_id', 'nombre_empleado', 'cargo', 'fecha', 'turno']
                    columnas_faltantes = [col for col in columnas_requeridas if col not in asignaciones_periodo_anterior_df.columns]
                    
                    if columnas_faltantes:
                        print(f"--- (generar_malla_turnos) ⚠️ ADVERTENCIA: asignaciones_periodo_anterior no tiene las columnas requeridas: {columnas_faltantes}")
                    else:
                        # Filtrar solo asignaciones anteriores a fecha_inicio (para evitar duplicados con el nuevo período)
                        fecha_inicio_dt = datetime.strptime(fecha_inicio, '%Y-%m-%d')
                        asignaciones_periodo_anterior_df = asignaciones_periodo_anterior_df[
                            pd.to_datetime(asignaciones_periodo_anterior_df['fecha']) < fecha_inicio_dt
                        ]
                        
                        if not asignaciones_periodo_anterior_df.empty:
                            # Convertir empleado_id a int para consistencia
                            asignaciones_periodo_anterior_df['empleado_id'] = asignaciones_periodo_anterior_df['empleado_id'].astype(int)
                            
                            # IMPORTANTE: Verificar si el período anterior ya está en el histórico de BD
                            # Si el período anterior ya está guardado en BD, no deberíamos agregarlo de nuevo
                            # Comparar por empleado_id y fecha para detectar duplicados
                            if not df_historico.empty:
                                # Crear un conjunto de tuplas (empleado_id, fecha) del histórico de BD
                                historico_bd_set = set(
                                    zip(
                                        df_historico['empleado_id'].astype(int),
                                        pd.to_datetime(df_historico['fecha']).dt.strftime('%Y-%m-%d')
                                    )
                                )
                                
                                # Filtrar asignaciones_periodo_anterior_df para excluir las que ya están en BD
                                asignaciones_periodo_anterior_df['fecha_str'] = pd.to_datetime(asignaciones_periodo_anterior_df['fecha']).dt.strftime('%Y-%m-%d')
                                asignaciones_periodo_anterior_df['empleado_id_int'] = asignaciones_periodo_anterior_df['empleado_id'].astype(int)
                                
                                antes_filtrado = len(asignaciones_periodo_anterior_df)
                                asignaciones_periodo_anterior_df = asignaciones_periodo_anterior_df[
                                    ~asignaciones_periodo_anterior_df.apply(
                                        lambda row: (row['empleado_id_int'], row['fecha_str']) in historico_bd_set,
                                        axis=1
                                    )
                                ]
                                
                                # Eliminar columnas temporales
                                asignaciones_periodo_anterior_df = asignaciones_periodo_anterior_df.drop(columns=['fecha_str', 'empleado_id_int'])
                                
                                filtrados = antes_filtrado - len(asignaciones_periodo_anterior_df)
                                if filtrados > 0:
                                    print(f"--- (generar_malla_turnos) ⚠️ Se filtraron {filtrados} asignaciones del período anterior que ya estaban en BD")
                            
                            if not asignaciones_periodo_anterior_df.empty:
                                # Concatenar con el histórico de BD
                                df_historico = pd.concat([df_historico, asignaciones_periodo_anterior_df], ignore_index=True)
                                
                                # Eliminar duplicados (mantener los del período anterior sobre los de BD si hay conflicto)
                                antes_duplicados = len(df_historico)
                                df_historico = df_historico.drop_duplicates(subset=['empleado_id', 'fecha'], keep='last')
                                duplicados_eliminados = antes_duplicados - len(df_historico)
                                
                                if duplicados_eliminados > 0:
                                    print(f"--- (generar_malla_turnos) ⚠️ Se eliminaron {duplicados_eliminados} duplicados al combinar histórico de BD con período anterior")
                                
                                # Ordenar por fecha y empleado
                                df_historico = df_historico.sort_values(['fecha', 'empleado_id']).reset_index(drop=True)
                                
                                print(f"--- (generar_malla_turnos) ✅ Histórico combinado (BD + período anterior): {len(df_historico)} registros")
                                print(f"--- (generar_malla_turnos) Rango de fechas en histórico combinado: {df_historico['fecha'].min()} a {df_historico['fecha'].max()}")
                            else:
                                print(f"--- (generar_malla_turnos) ⚠️ Todas las asignaciones del período anterior ya estaban en BD o son posteriores a fecha_inicio")
                        else:
                            print(f"--- (generar_malla_turnos) ⚠️ Todas las asignaciones del período anterior son posteriores a fecha_inicio, no se agregaron")
                
                # Actualizar lista de asignaciones históricas después de agregar período anterior
                asignaciones_historicas_list = df_historico.to_dict('records')
                print(f"--- (generar_malla_turnos) Histórico final (BD + período anterior): {len(asignaciones_historicas_list)} registros")
                
                # Procesar histórico por semana
                print("\n--- (generar_malla_turnos) Procesando histórico por semana...")
                try:
                    df_historico_procesado = procesar_historico_por_semana(
                        df_historico_input=df_historico,
                        grupo=grupo,
                        asignaciones_provisionales=None  # Por ahora no hay asignaciones provisionales
                    )
                    
                    if df_historico_procesado is not None and not df_historico_procesado.empty:
                        print("--- (generar_malla_turnos) Histórico procesado correctamente")
                        print(f"--- (generar_malla_turnos) Empleados en histórico procesado: {len(df_historico_procesado)}")
                        print(f"--- (generar_malla_turnos) Semanas procesadas: {len(df_historico_procesado.columns) - 3}")
                    else:
                        print("--- (generar_malla_turnos) El histórico procesado está vacío")
                        
                except Exception as e:
                    print(f"--- (generar_malla_turnos) ⚠️ ERROR al procesar histórico por semana: {str(e)}")
                    import traceback
                    print(f"--- (generar_malla_turnos) Traceback: {traceback.format_exc()}")
                    df_historico_procesado = None
            else:
                # No hay histórico de BD, pero puede haber asignaciones_periodo_anterior
                print("--- (generar_malla_turnos) No hay histórico de BD")
                asignaciones_historicas_list = []
                
                # Si hay asignaciones_periodo_anterior, crear df_historico desde ellas
                if asignaciones_periodo_anterior and len(asignaciones_periodo_anterior) > 0:
                    print(f"\n--- (generar_malla_turnos) Creando histórico desde asignaciones del período anterior...")
                    print(f"--- (generar_malla_turnos) Asignaciones del período anterior: {len(asignaciones_periodo_anterior)} registros")
                    
                    # Convertir asignaciones_periodo_anterior a DataFrame
                    asignaciones_periodo_anterior_df = pd.DataFrame(asignaciones_periodo_anterior)
                    
                    # Normalizar columnas si es necesario
                    if 'fecha' in asignaciones_periodo_anterior_df.columns:
                        # Convertir fecha a datetime si es string
                        if asignaciones_periodo_anterior_df['fecha'].dtype == 'object':
                            asignaciones_periodo_anterior_df['fecha'] = pd.to_datetime(asignaciones_periodo_anterior_df['fecha'])
                    
                    # Asegurar que tenga las columnas necesarias
                    columnas_requeridas = ['empleado_id', 'nombre_empleado', 'cargo', 'fecha', 'turno']
                    columnas_faltantes = [col for col in columnas_requeridas if col not in asignaciones_periodo_anterior_df.columns]
                    
                    if columnas_faltantes:
                        print(f"--- (generar_malla_turnos) ⚠️ ADVERTENCIA: asignaciones_periodo_anterior no tiene las columnas requeridas: {columnas_faltantes}")
                        df_historico = pd.DataFrame(columns=['empleado_id', 'nombre_empleado', 'cargo', 'fecha', 'turno'])
                    else:
                        # Filtrar solo asignaciones anteriores a fecha_inicio
                        fecha_inicio_dt = datetime.strptime(fecha_inicio, '%Y-%m-%d')
                        asignaciones_periodo_anterior_df = asignaciones_periodo_anterior_df[
                            pd.to_datetime(asignaciones_periodo_anterior_df['fecha']) < fecha_inicio_dt
                        ]
                        
                        if not asignaciones_periodo_anterior_df.empty:
                            # Convertir empleado_id a int para consistencia
                            asignaciones_periodo_anterior_df['empleado_id'] = asignaciones_periodo_anterior_df['empleado_id'].astype(int)
                            
                            # Ordenar por fecha y empleado
                            asignaciones_periodo_anterior_df = asignaciones_periodo_anterior_df.sort_values(['fecha', 'empleado_id']).reset_index(drop=True)
                            
                            df_historico = asignaciones_periodo_anterior_df
                            asignaciones_historicas_list = df_historico.to_dict('records')
                            
                            print(f"--- (generar_malla_turnos) ✅ Histórico creado desde período anterior: {len(df_historico)} registros")
                            print(f"--- (generar_malla_turnos) Rango de fechas en histórico: {df_historico['fecha'].min()} a {df_historico['fecha'].max()}")
                            
                            # Procesar histórico por semana
                            print("\n--- (generar_malla_turnos) Procesando histórico por semana...")
                            try:
                                df_historico_procesado = procesar_historico_por_semana(
                                    df_historico_input=df_historico,
                                    grupo=grupo,
                                    asignaciones_provisionales=None
                                )
                                
                                if df_historico_procesado is not None and not df_historico_procesado.empty:
                                    print("--- (generar_malla_turnos) Histórico procesado correctamente")
                                    print(f"--- (generar_malla_turnos) Empleados en histórico procesado: {len(df_historico_procesado)}")
                                    print(f"--- (generar_malla_turnos) Semanas procesadas: {len(df_historico_procesado.columns) - 3}")
                                else:
                                    print("--- (generar_malla_turnos) El histórico procesado está vacío")
                                    df_historico_procesado = None
                            except Exception as e:
                                print(f"--- (generar_malla_turnos) ⚠️ ERROR al procesar histórico por semana: {str(e)}")
                                import traceback
                                print(f"--- (generar_malla_turnos) Traceback: {traceback.format_exc()}")
                                df_historico_procesado = None
                        else:
                            print(f"--- (generar_malla_turnos) ⚠️ Todas las asignaciones del período anterior son posteriores a fecha_inicio")
                            df_historico = pd.DataFrame(columns=['empleado_id', 'nombre_empleado', 'cargo', 'fecha', 'turno'])
                            df_historico_procesado = None
                else:
                    print("--- (generar_malla_turnos) No hay histórico de BD ni asignaciones del período anterior")
                    df_historico = pd.DataFrame(columns=['empleado_id', 'nombre_empleado', 'cargo', 'fecha', 'turno'])
                    df_historico_procesado = None
            
        else:
            if not cargo:
                print("--- (generar_malla_turnos) No se puede obtener histórico: cargo no especificado")
            if not grupo:
                print("--- (generar_malla_turnos) No se puede procesar histórico: grupo no especificado")
            # Asegurar que las variables estén inicializadas
            if df_historico is None:
                df_historico = pd.DataFrame(columns=['empleado_id', 'nombre_empleado', 'cargo', 'fecha', 'turno'])
            if df_historico_procesado is None:
                df_historico_procesado = None
        
        print("="*80 + "\n")

        # ========================================================================
        # CALCULAR ESCENARIO DEL PERÍODO
        # ========================================================================
        escenario_periodo = None
        if cargo and fecha_inicio:
            try:
                print("\n--- (generar_malla_turnos) Calculando escenario del período...")
                escenario_periodo = calcular_escenario_periodo(
                    fecha_inicio=fecha_inicio,
                    cargo=cargo,
                    dias_festivos=dias_festivos,
                    asignaciones_periodo_anterior=asignaciones_periodo_anterior
                )
                
                if escenario_periodo:
                    print(f"--- (generar_malla_turnos) ✅ Escenario calculado: {escenario_periodo.get('escenario')} - {escenario_periodo.get('descripcion')}")
                else:
                    print("--- (generar_malla_turnos) ⚠️ No se pudo calcular el escenario")
                    
            except Exception as e:
                print(f"--- (generar_malla_turnos) ERROR al calcular escenario: {str(e)}")
                import traceback
                print(f"--- (generar_malla_turnos) Traceback: {traceback.format_exc()}")
        else:
            if not cargo:
                print("--- (generar_malla_turnos) No se puede calcular escenario: cargo no especificado")
            if not fecha_inicio:
                print("--- (generar_malla_turnos) No se puede calcular escenario: fecha_inicio no especificada")
        
        print("="*80 + "\n")

        # ========================================================================
        # CALCULAR MALLA DE TURNOS
        # ========================================================================
        # Crear logger para capturar los logs de asignación (ANTES de llamar a calcular_malla_turnos)
        logger = Logger(capturar_logs=True)
        set_logger(logger)
        
        df_malla = None
        asignaciones_pivotado = []
        malla_generada = False
        errores_asignacion = []  # Lista para recopilar todos los errores
        errores_asignacion = []  # Lista para recopilar todos los errores
        
        if escenario_periodo and escenario_periodo.get('escenario'):
            escenario = escenario_periodo.get('escenario')
            
            # Validar que se tengan los datos necesarios para calcular la malla
            print(f"\n--- (generar_malla_turnos) Validando datos para calcular malla...")
            print(f"--- (generar_malla_turnos) turnos: {turnos} (tipo: {type(turnos)}, vacío: {not turnos if turnos else True})")
            print(f"--- (generar_malla_turnos) secuencia: {secuencia} (tipo: {type(secuencia)}, vacío: {not secuencia if secuencia else True})")
            print(f"--- (generar_malla_turnos) lista_empleados_calcular: {lista_empleados_calcular} (tipo: {type(lista_empleados_calcular)}, vacío: {not lista_empleados_calcular if lista_empleados_calcular else True})")
            
            if turnos and secuencia and lista_empleados_calcular:
                try:
                    print("\n--- (generar_malla_turnos) Llamando a calcular_malla_turnos...")
                    
                    # Asegurar que siempre se pase el histórico procesado (incluso si está vacío)
                    # Si df_historico_procesado es None, crear un DataFrame vacío con el formato correcto
                    if df_historico_procesado is None or df_historico_procesado.empty:
                        df_historico_para_calculo = pd.DataFrame(columns=['Empleado', 'NombreEmpleado', 'Cargo'])
                        print("--- (generar_malla_turnos) ⚠️ df_historico_procesado está vacío o None, usando DataFrame vacío")
                    else:
                        df_historico_para_calculo = df_historico_procesado
                        print(f"--- (generar_malla_turnos) ✅ Pasando df_historico_procesado con {len(df_historico_para_calculo)} empleados y {len(df_historico_para_calculo.columns) - 3} semanas")
                    
                    # Obtener información del último día histórico desde escenario_periodo
                    ultimo_dia_historico = escenario_periodo.get('ultimo_dia_historico') if escenario_periodo else None
                    
                    resultado_calculo = calcular_malla_turnos(
                        escenario=escenario,
                        lista_empleados_calcular=lista_empleados_calcular,
                        empleados_vac=empleados_vac,
                        empleados_inc=empleados_inc,
                        empleados_lic=empleados_lic,
                        fecha_inicio=fecha_inicio,
                        fecha_fin=fecha_fin,
                        cargo=cargo,
                        secuencia=secuencia,
                        multiplicador=multiplicador,
                        grupo=grupo,
                        df_historico=df_historico_para_calculo,  # Histórico procesado (por semana) para seleccionador_equitativo
                        df_historico_original=df_historico,  # Histórico original (por día) para concatenar
                        dias_festivos=dias_festivos,
                        asignaciones_periodo_anterior=asignaciones_periodo_anterior,
                        turnos=turnos,
                        ultimo_dia_historico=ultimo_dia_historico
                    )
                    
                    # Obtener df_malla del resultado
                    if resultado_calculo.get('success') and 'df_malla' in resultado_calculo:
                        df_malla = resultado_calculo['df_malla']
                        malla_generada = True
                        print(f"--- (generar_malla_turnos) ✅ Malla calculada exitosamente: {len(df_malla)} asignaciones")
                        
                        # DEBUG: Verificar contenido del df_malla recibido
                        if df_malla is not None and not df_malla.empty:
                            print(f"--- (generar_malla_turnos) DEBUG: df_malla recibido tiene {len(df_malla)} filas")
                            if 'Día' in df_malla.columns:
                                fechas_unicas = df_malla['Día'].unique()
                                print(f"--- (generar_malla_turnos) DEBUG: Rango de fechas en df_malla: {min(fechas_unicas)} a {max(fechas_unicas)}")
                                print(f"--- (generar_malla_turnos) DEBUG: Total fechas únicas en df_malla: {len(fechas_unicas)}")
                                # Verificar si hay fechas antes de fecha_inicio (histórico)
                                fecha_inicio_dt_check = datetime.strptime(fecha_inicio, '%Y-%m-%d')
                                fechas_historicas = [f for f in fechas_unicas if datetime.strptime(f, '%Y-%m-%d') < fecha_inicio_dt_check]
                                print(f"--- (generar_malla_turnos) DEBUG: Fechas históricas (antes de {fecha_inicio}): {len(fechas_historicas)} fechas")
                                if len(fechas_historicas) > 0:
                                    print(f"--- (generar_malla_turnos) DEBUG: Ejemplo de fechas históricas: {fechas_historicas[:5]}")
                            print(f"--- (generar_malla_turnos) DEBUG: Columnas en df_malla: {list(df_malla.columns)}")
                        
                        # Verificar si df_malla incluye días fuera del período
                        fecha_fin_es_especial_check = es_dia_especial(fecha_fin, dias_festivos)
                        if fecha_fin_es_especial_check and df_malla is not None and not df_malla.empty:
                            fecha_fin_dt_check = datetime.strptime(fecha_fin, '%Y-%m-%d')
                            df_malla['Día_dt_temp'] = pd.to_datetime(df_malla['Día'])
                            dias_fuera_en_df = df_malla[df_malla['Día_dt_temp'] > fecha_fin_dt_check]
                            print(f"--- (generar_malla_turnos) DEBUG: df_malla recibido tiene {len(dias_fuera_en_df)} asignaciones fuera del período")
                            if not dias_fuera_en_df.empty:
                                fechas_fuera_ejemplo = dias_fuera_en_df['Día'].unique()[:5].tolist()
                                print(f"--- (generar_malla_turnos) DEBUG: Ejemplo de fechas fuera del período en df_malla recibido: {fechas_fuera_ejemplo}")
                            df_malla = df_malla.drop(columns=['Día_dt_temp'])
                        
                        # Convertir df_malla a formato pivotado
                        if df_malla is not None and not df_malla.empty:
                            print("\n--- (generar_malla_turnos) Convirtiendo malla a formato pivotado...")
                            
                            # Verificar y eliminar duplicados antes de pivotar
                            # Un empleado no debería tener múltiples asignaciones para el mismo día
                            antes_duplicados = len(df_malla)
                            df_malla = df_malla.drop_duplicates(subset=['Día', 'Empleado'], keep='last')
                            duplicados_eliminados = antes_duplicados - len(df_malla)
                            if duplicados_eliminados > 0:
                                print(f"--- (generar_malla_turnos) ⚠️ Se eliminaron {duplicados_eliminados} asignaciones duplicadas antes de pivotar")
                            
                            # Obtener IDs de empleados únicos del df_malla
                            empleados_ids = df_malla['Empleado'].unique().tolist()
                            empleados_ids_int = [int(emp) for emp in empleados_ids]
                            
                            print(f"--- (generar_malla_turnos) DEBUG: Total empleados únicos en df_malla: {len(empleados_ids)}")
                            print(f"--- (generar_malla_turnos) DEBUG: Total asignaciones en df_malla: {len(df_malla)}")
                            
                            # Obtener nombres y cargos de empleados desde la base de datos
                            empleados_info = {}
                            try:
                                empleados_queryset = Empleado.objects.filter(
                                    cod_empleado__in=empleados_ids_int
                                ).values('cod_empleado', 'nombre_empleado', 'cargo')
                                
                                for emp in empleados_queryset:
                                    empleados_info[int(emp['cod_empleado'])] = {
                                        'nombre': emp['nombre_empleado'],
                                        'cargo': emp['cargo']
                                    }
                                
                                print(f"--- (generar_malla_turnos) Información de empleados obtenida: {len(empleados_info)} empleados")
                            except Exception as e:
                                print(f"--- (generar_malla_turnos) ⚠️ ERROR al obtener información de empleados: {str(e)}")
                            
                            # Pivotar el DataFrame
                            df_malla_pivotado = df_malla.pivot_table(
                                index='Empleado',
                                columns='Día',
                                values='Turno',
                                aggfunc='first'
                            ).reset_index()
                            
                            # DEBUG: Verificar fechas después del pivot
                            print(f"--- (generar_malla_turnos) DEBUG: Después del pivot, df_malla_pivotado tiene {len(df_malla_pivotado)} filas")
                            columnas_despues_pivot = [col for col in df_malla_pivotado.columns if col != 'Empleado']
                            print(f"--- (generar_malla_turnos) DEBUG: Total columnas de fechas después del pivot: {len(columnas_despues_pivot)}")
                            
                            # Verificar si hay fechas históricas en el pivot
                            fecha_inicio_dt_pivot = datetime.strptime(fecha_inicio, '%Y-%m-%d')
                            fechas_historicas_pivot = [f for f in columnas_despues_pivot if isinstance(f, str) and len(f) == 10 and datetime.strptime(f, '%Y-%m-%d') < fecha_inicio_dt_pivot]
                            print(f"--- (generar_malla_turnos) DEBUG: Fechas históricas en pivot (antes de {fecha_inicio}): {len(fechas_historicas_pivot)} fechas")
                            if len(fechas_historicas_pivot) > 0:
                                print(f"--- (generar_malla_turnos) DEBUG: Ejemplo de fechas históricas en pivot: {sorted(fechas_historicas_pivot)[:5]}")
                            
                            # Agregar columnas NombreEmpleado y Cargo
                            df_malla_pivotado['NombreEmpleado'] = df_malla_pivotado['Empleado'].apply(
                                lambda x: empleados_info.get(int(x), {}).get('nombre', '') if int(x) in empleados_info else ''
                            )
                            df_malla_pivotado['Cargo'] = df_malla_pivotado['Empleado'].apply(
                                lambda x: empleados_info.get(int(x), {}).get('cargo', cargo) if int(x) in empleados_info else cargo
                            )
                            
                            # Reordenar columnas: Empleado, NombreEmpleado, Cargo, luego fechas
                            columnas_fijas = ['Empleado', 'NombreEmpleado', 'Cargo']
                            columnas_fechas = [col for col in df_malla_pivotado.columns if col not in columnas_fijas]
                            
                            # Ordenar fechas de forma segura
                            def ordenar_fecha(fecha_str):
                                try:
                                    return datetime.strptime(fecha_str, '%Y-%m-%d')
                                except (ValueError, TypeError):
                                    return datetime.min
                            
                            columnas_fechas_ordenadas = sorted(columnas_fechas, key=ordenar_fecha)
                            columnas_finales = columnas_fijas + columnas_fechas_ordenadas
                            df_malla_pivotado = df_malla_pivotado[columnas_finales]
                            
                            # DEBUG: Verificar fechas después de ordenar
                            fechas_historicas_finales = [f for f in columnas_fechas_ordenadas if isinstance(f, str) and len(f) == 10 and datetime.strptime(f, '%Y-%m-%d') < fecha_inicio_dt_pivot]
                            print(f"--- (generar_malla_turnos) DEBUG: Fechas históricas en columnas finales: {len(fechas_historicas_finales)} fechas")
                            if len(fechas_historicas_finales) > 0:
                                print(f"--- (generar_malla_turnos) DEBUG: Rango de fechas históricas finales: {min(fechas_historicas_finales)} a {max(fechas_historicas_finales)}")
                            
                            # Reemplazar NaN con None para JSON
                            df_malla_pivotado = df_malla_pivotado.where(pd.notna(df_malla_pivotado), None)
                            
                            # Convertir Empleado a int para consistencia
                            df_malla_pivotado['Empleado'] = df_malla_pivotado['Empleado'].astype(int)
                            
                            # Convertir a lista de diccionarios
                            asignaciones_pivotado = df_malla_pivotado.to_dict('records')
                            
                            # Verificar que no haya empleados duplicados después del pivot
                            empleados_unicos = set()
                            empleados_duplicados = []
                            for asignacion in asignaciones_pivotado:
                                empleado_id = asignacion.get('Empleado')
                                if empleado_id in empleados_unicos:
                                    empleados_duplicados.append(empleado_id)
                                else:
                                    empleados_unicos.add(empleado_id)
                            
                            if empleados_duplicados:
                                print(f"--- (generar_malla_turnos) ⚠️ ADVERTENCIA: Se encontraron {len(empleados_duplicados)} empleados duplicados después del pivot: {empleados_duplicados}")
                                # Eliminar duplicados manteniendo el último
                                asignaciones_pivotado_unicos = {}
                                for asignacion in asignaciones_pivotado:
                                    empleado_id = asignacion.get('Empleado')
                                    asignaciones_pivotado_unicos[empleado_id] = asignacion
                                asignaciones_pivotado = list(asignaciones_pivotado_unicos.values())
                                print(f"--- (generar_malla_turnos) ✅ Duplicados eliminados. Total empleados únicos: {len(asignaciones_pivotado)}")
                            
                            # Limpiar valores: convertir None explícitos y asegurar que los turnos sean strings válidos
                            for asignacion in asignaciones_pivotado:
                                for key, value in asignacion.items():
                                    if pd.isna(value) or value is None or (isinstance(value, float) and pd.isna(value)):
                                        asignacion[key] = None
                                    elif isinstance(value, str) and (value.lower() == 'none' or value.lower() == 'nan'):
                                        asignacion[key] = None
                                    elif value is not None:
                                        # Asegurar que los turnos sean strings
                                        asignacion[key] = str(value)
                            
                            print(f"--- (generar_malla_turnos) ✅ Malla convertida a formato pivotado: {len(asignaciones_pivotado)} empleados")
                            print(f"--- (generar_malla_turnos) Fechas en malla: {len(columnas_fechas_ordenadas)} días")
                            if asignaciones_pivotado:
                                print(f"--- (generar_malla_turnos) DEBUG: Primera asignación muestra {len([k for k in asignaciones_pivotado[0].keys() if k not in ['Empleado', 'NombreEmpleado', 'Cargo']])} fechas")
                                print(f"--- (generar_malla_turnos) DEBUG: Ejemplo de asignación: Empleado={asignaciones_pivotado[0].get('Empleado')}, Nombre={asignaciones_pivotado[0].get('NombreEmpleado')}")
                            
                            # ========================================================================
                            # ASIGNAR DÍAS ESPECIALES (SÁBADOS, DOMINGOS, FESTIVOS)
                            # ========================================================================
                            print(f"\n--- (generar_malla_turnos) DEBUG: Verificando condiciones para días especiales:")
                            print(f"--- (generar_malla_turnos) DEBUG:   - turnos_finesemana: {turnos_finesemana} (tipo: {type(turnos_finesemana)}, bool: {bool(turnos_finesemana)})")
                            print(f"--- (generar_malla_turnos) DEBUG:   - horarios_turnos: {len(horarios_turnos) if horarios_turnos else 0} turnos (tipo: {type(horarios_turnos)}, bool: {bool(horarios_turnos)})")
                            print(f"--- (generar_malla_turnos) DEBUG:   - dias_festivos: {len(dias_festivos) if dias_festivos else 0} días (tipo: {type(dias_festivos)}, bool: {bool(dias_festivos)})")
                            print(f"--- (generar_malla_turnos) DEBUG:   - Condición completa: {bool(turnos_finesemana and horarios_turnos and dias_festivos)}")
                            
                            if turnos_finesemana and horarios_turnos and dias_festivos:
                                try:
                                    print("\n--- (generar_malla_turnos) Asignando días especiales...")
                                    
                                    # Verificar si hay días especiales en el período
                                    fecha_inicio_dt = datetime.strptime(fecha_inicio, '%Y-%m-%d')
                                    fecha_fin_dt = datetime.strptime(fecha_fin, '%Y-%m-%d')
                                    
                                    hay_dias_especiales = False
                                    fecha_actual = fecha_inicio_dt
                                    while fecha_actual <= fecha_fin_dt:
                                        fecha_str = fecha_actual.strftime('%Y-%m-%d')
                                        if es_dia_especial(fecha_str, dias_festivos):
                                            hay_dias_especiales = True
                                            break
                                        fecha_actual += timedelta(days=1)
                                    
                                    if hay_dias_especiales:
                                        print("--- (generar_malla_turnos) ✅ Se detectaron días especiales en el período")
                                        
                                        # Convertir lista de empleados a enteros
                                        lista_empleados_int = [int(emp) for emp in lista_empleados_calcular]
                                        
                                        # Convertir df_malla (días regulares) a diccionario de asignaciones futuras regulares
                                        # Formato: {empleado_id: {fecha_str: turno}}
                                        asignaciones_futuras_regulares = {}
                                        fecha_fin_es_especial_check = es_dia_especial(fecha_fin, dias_festivos)
                                        fecha_fin_dt_check = datetime.strptime(fecha_fin, '%Y-%m-%d')
                                        
                                        if df_malla is not None and not df_malla.empty:
                                            # Verificar si hay días fuera del período en df_malla
                                            if fecha_fin_es_especial_check:
                                                df_malla['Día_dt_temp'] = pd.to_datetime(df_malla['Día'])
                                                dias_fuera_en_df = df_malla[df_malla['Día_dt_temp'] > fecha_fin_dt_check]
                                                print(f"--- (generar_malla_turnos) DEBUG: df_malla tiene {len(dias_fuera_en_df)} asignaciones fuera del período")
                                                if not dias_fuera_en_df.empty:
                                                    fechas_fuera_ejemplo = dias_fuera_en_df['Día'].unique()[:5].tolist()
                                                    print(f"--- (generar_malla_turnos) DEBUG: Ejemplo de fechas fuera del período en df_malla: {fechas_fuera_ejemplo}")
                                                df_malla = df_malla.drop(columns=['Día_dt_temp'])
                                            
                                            for _, row in df_malla.iterrows():
                                                empleado_id = int(row['Empleado'])
                                                fecha_str = str(row['Día'])
                                                turno = row['Turno']
                                                
                                                # Incluir TODAS las asignaciones, incluso las que están fuera del período
                                                # (se filtrarán después)
                                                if empleado_id not in asignaciones_futuras_regulares:
                                                    asignaciones_futuras_regulares[empleado_id] = {}
                                                asignaciones_futuras_regulares[empleado_id][fecha_str] = turno
                                        
                                        # Verificar cuántas asignaciones fuera del período se incluyeron
                                        if fecha_fin_es_especial_check:
                                            total_asignaciones_futuras = sum(len(fechas) for fechas in asignaciones_futuras_regulares.values())
                                            asignaciones_fuera_periodo = 0
                                            for emp_id, fechas_dict in asignaciones_futuras_regulares.items():
                                                for fecha_str in fechas_dict.keys():
                                                    fecha_dt = datetime.strptime(fecha_str, '%Y-%m-%d')
                                                    if fecha_dt > fecha_fin_dt_check:
                                                        asignaciones_fuera_periodo += 1
                                            print(f"--- (generar_malla_turnos) Asignaciones futuras regulares preparadas: {len(asignaciones_futuras_regulares)} empleados, {total_asignaciones_futuras} asignaciones totales")
                                            print(f"--- (generar_malla_turnos) ✅ Incluidas {asignaciones_fuera_periodo} asignaciones fuera del período en asignaciones_futuras_regulares")
                                        else:
                                            print(f"--- (generar_malla_turnos) Asignaciones futuras regulares preparadas: {len(asignaciones_futuras_regulares)} empleados")
                                        
                                        # ========================================================================
                                        # FILTRAR df_malla PARA EXCLUIR SOLO DÍAS FUERA DEL PERÍODO (NO EL HISTÓRICO)
                                        # IMPORTANTE: 
                                        # - Esto se hace DESPUÉS de preparar asignaciones_futuras_regulares
                                        # - Solo elimina días que están DESPUÉS de fecha_fin (días fuera del período calculados para validar días especiales)
                                        # - NO elimina el histórico (que está ANTES de fecha_inicio)
                                        # - El histórico se mantiene para mostrarlo en la vista previa
                                        # ========================================================================
                                        fecha_fin_es_especial = es_dia_especial(fecha_fin, dias_festivos)
                                        if fecha_fin_es_especial and df_malla is not None and not df_malla.empty:
                                            print(f"--- (generar_malla_turnos) Filtrando df_malla para excluir SOLO días fuera del período (después de fecha_fin)...")
                                            antes_filtro = len(df_malla)
                                            fecha_fin_dt = datetime.strptime(fecha_fin, '%Y-%m-%d')
                                            
                                            # Convertir columna 'Día' a datetime si es necesario
                                            if 'Día' in df_malla.columns:
                                                # Crear columna temporal con datetime para filtrar
                                                df_malla['Día_dt'] = pd.to_datetime(df_malla['Día'])
                                                
                                                # Filtrar SOLO días DESPUÉS de fecha_fin (días fuera del período)
                                                # NO filtrar días ANTES de fecha_inicio (histórico se mantiene)
                                                df_malla = df_malla[
                                                    df_malla['Día_dt'] <= fecha_fin_dt
                                                ].copy()
                                                
                                                # Eliminar columna temporal
                                                df_malla = df_malla.drop(columns=['Día_dt'])
                                                
                                                despues_filtro = len(df_malla)
                                                print(f"--- (generar_malla_turnos) df_malla filtrado: {antes_filtro} -> {despues_filtro} (eliminadas {antes_filtro - despues_filtro} filas después de fecha_fin)")
                                                print(f"--- (generar_malla_turnos) ✅ Histórico (antes de fecha_inicio) se mantiene para la vista previa")
                                        
                                        # Preparar asignaciones previas (del período anterior si aplica)
                                        asignaciones_previas = {}
                                        if asignaciones_periodo_anterior:
                                            for asignacion in asignaciones_periodo_anterior:
                                                empleado_id = asignacion.get('empleado_id')
                                                fecha_str = asignacion.get('fecha')
                                                turno = asignacion.get('turno')
                                                
                                                if empleado_id and fecha_str and turno:
                                                    empleado_id_int = int(empleado_id)
                                                    if empleado_id_int not in asignaciones_previas:
                                                        asignaciones_previas[empleado_id_int] = {}
                                                    asignaciones_previas[empleado_id_int][fecha_str] = turno
                                        
                                        print(f"--- (generar_malla_turnos) Asignaciones previas preparadas: {len(asignaciones_previas)} empleados")
                                        
                                        # Calcular scoring de fines de semana
                                        print("--- (generar_malla_turnos) Calculando scoring de fines de semana...")
                                        scoring_finesemana = calcular_scoring_finesemana(
                                            list_empleados=lista_empleados_int,
                                            cargo=cargo,
                                            fecha_limite=fecha_inicio_dt,
                                            horarios_turnos=horarios_turnos,
                                            dias_festivos=dias_festivos or []
                                        )
                                        
                                        print(f"--- (generar_malla_turnos) ✅ Scoring calculado para {len(scoring_finesemana)} empleados")
                                        
                                        # Asignar turnos para días especiales
                                        print("--- (generar_malla_turnos) Asignando turnos para días especiales...")
                                        df_asignaciones_especiales = asignar_turnos_finesemana(
                                            list_empleados=lista_empleados_int,
                                            turnos_finesemana=turnos_finesemana,
                                            dias_festivos=dias_festivos or [],
                                            fecha_inicio=fecha_inicio,
                                            fecha_fin=fecha_fin,
                                            cargo=cargo,
                                            grupo=grupo_normalizado or '',
                                            horarios_turnos=horarios_turnos,
                                            scoring_finesemana=scoring_finesemana,
                                            asignaciones_futuras_regulares=asignaciones_futuras_regulares,
                                            asignaciones_previas=asignaciones_previas
                                        )
                                        
                                        print(f"--- (generar_malla_turnos) ✅ Asignaciones especiales generadas: {len(df_asignaciones_especiales)} asignaciones")
                                        
                                        # Recopilar errores de asignación de días especiales
                                        errores_especiales = []
                                        if hasattr(df_asignaciones_especiales, 'attrs') and 'errores' in df_asignaciones_especiales.attrs:
                                            errores_especiales = df_asignaciones_especiales.attrs['errores']
                                            if errores_especiales:
                                                print(f"--- (generar_malla_turnos) ⚠️ Se encontraron {len(errores_especiales)} errores en días especiales")
                                                # Agregar errores a la lista general
                                                errores_asignacion.extend(errores_especiales)
                                                for i, error in enumerate(errores_especiales):
                                                    print(f"--- (generar_malla_turnos) Error {i+1}: {error.get('fecha', 'N/A')} - {error.get('mensaje', 'N/A')}")
                                        
                                        # Concatenar días especiales con días regulares
                                        if df_asignaciones_especiales is not None and not df_asignaciones_especiales.empty:
                                            print("--- (generar_malla_turnos) Concatenando días especiales con días regulares...")
                                            df_malla_completa = pd.concat([df_malla, df_asignaciones_especiales], ignore_index=True)
                                            
                                            # Ordenar por fecha y empleado
                                            df_malla_completa = df_malla_completa.sort_values(['Día', 'Empleado']).reset_index(drop=True)
                                            
                                            # Actualizar df_malla
                                            df_malla = df_malla_completa
                                            
                                            print(f"--- (generar_malla_turnos) ✅ Malla completa (regulares + especiales): {len(df_malla)} asignaciones")
                                            
                                            # Verificar y eliminar duplicados antes de re-pivotar
                                            antes_duplicados = len(df_malla)
                                            df_malla = df_malla.drop_duplicates(subset=['Día', 'Empleado'], keep='last')
                                            duplicados_eliminados = antes_duplicados - len(df_malla)
                                            if duplicados_eliminados > 0:
                                                print(f"--- (generar_malla_turnos) ⚠️ Se eliminaron {duplicados_eliminados} asignaciones duplicadas antes de re-pivotar")
                                            
                                            # ========================================================================
                                            # PROCESAR AUSENCIAS (VAC, INC, LIC)
                                            # ========================================================================
                                            print("\n--- (generar_malla_turnos) Procesando ausencias (VAC, INC, LIC)...")
                                            
                                            # Generar todas las fechas del período
                                            fecha_inicio_dt = datetime.strptime(fecha_inicio, '%Y-%m-%d')
                                            fecha_fin_dt = datetime.strptime(fecha_fin, '%Y-%m-%d')
                                            
                                            asignaciones_ausencias = []
                                            
                                            # Procesar empleados en vacaciones
                                            if empleados_vac:
                                                print(f"--- (generar_malla_turnos) Procesando {len(empleados_vac)} empleados en vacaciones...")
                                                for emp_vac in empleados_vac:
                                                    empleado_id = int(emp_vac.get('id', 0))
                                                    if empleado_id > 0:
                                                        fecha_actual = fecha_inicio_dt
                                                        while fecha_actual <= fecha_fin_dt:
                                                            fecha_str = fecha_actual.strftime('%Y-%m-%d')
                                                            asignaciones_ausencias.append({
                                                                'Día': fecha_str,
                                                                'Turno': 'VAC',
                                                                'Empleado': empleado_id
                                                            })
                                                            fecha_actual += timedelta(days=1)
                                            
                                            # Procesar empleados en incapacidades
                                            if empleados_inc:
                                                print(f"--- (generar_malla_turnos) Procesando {len(empleados_inc)} empleados en incapacidades...")
                                                for emp_inc in empleados_inc:
                                                    empleado_id = int(emp_inc.get('id', 0))
                                                    if empleado_id > 0:
                                                        fecha_actual = fecha_inicio_dt
                                                        while fecha_actual <= fecha_fin_dt:
                                                            fecha_str = fecha_actual.strftime('%Y-%m-%d')
                                                            asignaciones_ausencias.append({
                                                                'Día': fecha_str,
                                                                'Turno': 'INC',
                                                                'Empleado': empleado_id
                                                            })
                                                            fecha_actual += timedelta(days=1)
                                            
                                            # Procesar empleados en licencias
                                            if empleados_lic:
                                                print(f"--- (generar_malla_turnos) Procesando {len(empleados_lic)} empleados en licencias...")
                                                for emp_lic in empleados_lic:
                                                    empleado_id = int(emp_lic.get('id', 0))
                                                    if empleado_id > 0:
                                                        fecha_actual = fecha_inicio_dt
                                                        while fecha_actual <= fecha_fin_dt:
                                                            fecha_str = fecha_actual.strftime('%Y-%m-%d')
                                                            asignaciones_ausencias.append({
                                                                'Día': fecha_str,
                                                                'Turno': 'LIC',
                                                                'Empleado': empleado_id
                                                            })
                                                            fecha_actual += timedelta(days=1)
                                            
                                            # Concatenar ausencias con malla completa (las ausencias tienen prioridad)
                                            if asignaciones_ausencias:
                                                print(f"--- (generar_malla_turnos) ✅ Total asignaciones de ausencias creadas: {len(asignaciones_ausencias)}")
                                                
                                                # Debug: contar ausencias por tipo
                                                vac_count = sum(1 for a in asignaciones_ausencias if a.get('Turno') == 'VAC')
                                                inc_count = sum(1 for a in asignaciones_ausencias if a.get('Turno') == 'INC')
                                                lic_count = sum(1 for a in asignaciones_ausencias if a.get('Turno') == 'LIC')
                                                print(f"--- (generar_malla_turnos) DEBUG: VAC={vac_count}, INC={inc_count}, LIC={lic_count}")
                                                
                                                df_ausencias = pd.DataFrame(asignaciones_ausencias)
                                                
                                                # Concatenar: regulares + especiales + ausencias (las ausencias tienen prioridad)
                                                print("--- (generar_malla_turnos) Concatenando ausencias con malla completa...")
                                                antes_concat = len(df_malla)
                                                df_malla = pd.concat([df_malla, df_ausencias], ignore_index=True)
                                                despues_concat = len(df_malla)
                                                print(f"--- (generar_malla_turnos) DEBUG: Antes concatenar: {antes_concat}, Después: {despues_concat}")
                                                
                                                # Ordenar por fecha, empleado y prioridad (VAC/INC/LIC tienen prioridad)
                                                # Crear columna de prioridad: VAC/INC/LIC = 1, otros = 2
                                                def obtener_prioridad(turno):
                                                    turno_upper = str(turno).upper() if turno else ''
                                                    if turno_upper in ['VAC', 'INC', 'LIC']:
                                                        return 1
                                                    return 2
                                                
                                                df_malla['prioridad'] = df_malla['Turno'].apply(obtener_prioridad)
                                                df_malla = df_malla.sort_values(['Día', 'Empleado', 'prioridad'], ascending=[True, True, True]).reset_index(drop=True)
                                                
                                                # Debug: verificar que las ausencias quedaron primero
                                                if empleados_inc:
                                                    for emp_inc in empleados_inc[:1]:  # Solo el primero para debug
                                                        empleado_id = int(emp_inc.get('id', 0))
                                                        if empleado_id > 0:
                                                            emp_df = df_malla[df_malla['Empleado'] == empleado_id]
                                                            if not emp_df.empty:
                                                                primera_fecha = emp_df.iloc[0]['Día']
                                                                turno_primera = emp_df.iloc[0]['Turno']
                                                                print(f"--- (generar_malla_turnos) DEBUG: Empleado {empleado_id}, primera fecha {primera_fecha}, turno: {turno_primera}")
                                                
                                                # Eliminar duplicados manteniendo las ausencias (keep='first' porque las ausencias tienen prioridad menor = 1)
                                                antes_duplicados = len(df_malla)
                                                df_malla = df_malla.drop_duplicates(subset=['Día', 'Empleado'], keep='first')
                                                duplicados_eliminados = antes_duplicados - len(df_malla)
                                                if duplicados_eliminados > 0:
                                                    print(f"--- (generar_malla_turnos) ⚠️ Se eliminaron {duplicados_eliminados} asignaciones duplicadas (las ausencias tienen prioridad)")
                                                
                                                # Debug: verificar que las ausencias se mantuvieron después de eliminar duplicados
                                                if empleados_inc:
                                                    for emp_inc in empleados_inc[:1]:  # Solo el primero para debug
                                                        empleado_id = int(emp_inc.get('id', 0))
                                                        if empleado_id > 0:
                                                            emp_df = df_malla[df_malla['Empleado'] == empleado_id]
                                                            inc_count = len(emp_df[emp_df['Turno'] == 'INC'])
                                                            print(f"--- (generar_malla_turnos) DEBUG: Empleado {empleado_id} tiene {inc_count} asignaciones INC después de eliminar duplicados")
                                                
                                                # Eliminar columna de prioridad
                                                df_malla = df_malla.drop(columns=['prioridad'])
                                                
                                                print(f"--- (generar_malla_turnos) ✅ Malla completa (regulares + especiales + ausencias): {len(df_malla)} asignaciones")
                                            else:
                                                print("--- (generar_malla_turnos) ℹ️ No hay ausencias para procesar")
                                            
                                            # Re-pivotar el DataFrame completo
                                            print("--- (generar_malla_turnos) Re-pivoteando malla completa...")
                                            
                                            # Obtener IDs de empleados únicos del df_malla completo
                                            empleados_ids = df_malla['Empleado'].unique().tolist()
                                            empleados_ids_int = [int(emp) for emp in empleados_ids]
                                            
                                            print(f"--- (generar_malla_turnos) DEBUG: Total empleados únicos en df_malla completo: {len(empleados_ids)}")
                                            print(f"--- (generar_malla_turnos) DEBUG: Total asignaciones en df_malla completo: {len(df_malla)}")
                                            
                                            # Obtener nombres y cargos de empleados desde la base de datos
                                            empleados_info = {}
                                            try:
                                                empleados_queryset = Empleado.objects.filter(
                                                    cod_empleado__in=empleados_ids_int
                                                ).values('cod_empleado', 'nombre_empleado', 'cargo')
                                                
                                                for emp in empleados_queryset:
                                                    empleados_info[int(emp['cod_empleado'])] = {
                                                        'nombre': emp['nombre_empleado'],
                                                        'cargo': emp['cargo']
                                                    }
                                                
                                                print(f"--- (generar_malla_turnos) Información de empleados obtenida: {len(empleados_info)} empleados")
                                            except Exception as e:
                                                print(f"--- (generar_malla_turnos) ⚠️ ERROR al obtener información de empleados: {str(e)}")
                                            
                                            # Pivotar el DataFrame completo
                                            df_malla_pivotado = df_malla.pivot_table(
                                                index='Empleado',
                                                columns='Día',
                                                values='Turno',
                                                aggfunc='first'
                                            ).reset_index()
                                            
                                            # Debug: verificar que las ausencias se mantuvieron después del pivot
                                            if empleados_inc:
                                                for emp_inc in empleados_inc[:1]:  # Solo el primero para debug
                                                    empleado_id = int(emp_inc.get('id', 0))
                                                    if empleado_id > 0:
                                                        if empleado_id in df_malla_pivotado['Empleado'].values:
                                                            emp_row = df_malla_pivotado[df_malla_pivotado['Empleado'] == empleado_id].iloc[0]
                                                            fecha_cols = [col for col in emp_row.index if col not in ['Empleado', 'NombreEmpleado', 'Cargo']]
                                                            inc_count = sum(1 for col in fecha_cols if str(emp_row[col]).upper() == 'INC')
                                                            print(f"--- (generar_malla_turnos) DEBUG: Después del pivot, empleado {empleado_id} tiene {inc_count} fechas con INC de {len(fecha_cols)} totales")
                                                        else:
                                                            print(f"--- (generar_malla_turnos) ⚠️ ERROR: Empleado {empleado_id} no encontrado en df_malla_pivotado")
                                            
                                            # Agregar columnas NombreEmpleado y Cargo
                                            df_malla_pivotado['NombreEmpleado'] = df_malla_pivotado['Empleado'].apply(
                                                lambda x: empleados_info.get(int(x), {}).get('nombre', '') if int(x) in empleados_info else ''
                                            )
                                            df_malla_pivotado['Cargo'] = df_malla_pivotado['Empleado'].apply(
                                                lambda x: empleados_info.get(int(x), {}).get('cargo', cargo) if int(x) in empleados_info else cargo
                                            )
                                            
                                            # Reordenar columnas: Empleado, NombreEmpleado, Cargo, luego fechas
                                            columnas_fijas = ['Empleado', 'NombreEmpleado', 'Cargo']
                                            columnas_fechas = [col for col in df_malla_pivotado.columns if col not in columnas_fijas]
                                            
                                            # Ordenar fechas de forma segura
                                            def ordenar_fecha(fecha_str):
                                                try:
                                                    return datetime.strptime(fecha_str, '%Y-%m-%d')
                                                except (ValueError, TypeError):
                                                    return datetime.min
                                            
                                            columnas_fechas_ordenadas = sorted(columnas_fechas, key=ordenar_fecha)
                                            columnas_finales = columnas_fijas + columnas_fechas_ordenadas
                                            df_malla_pivotado = df_malla_pivotado[columnas_finales]
                                            
                                            # Reemplazar NaN con None para JSON
                                            df_malla_pivotado = df_malla_pivotado.where(pd.notna(df_malla_pivotado), None)
                                            
                                            # Convertir Empleado a int para consistencia
                                            df_malla_pivotado['Empleado'] = df_malla_pivotado['Empleado'].astype(int)
                                            
                                            # Convertir a lista de diccionarios
                                            asignaciones_pivotado = df_malla_pivotado.to_dict('records')
                                            
                                            # Verificar que no haya empleados duplicados después del pivot
                                            empleados_unicos = set()
                                            empleados_duplicados = []
                                            for asignacion in asignaciones_pivotado:
                                                empleado_id = asignacion.get('Empleado')
                                                if empleado_id in empleados_unicos:
                                                    empleados_duplicados.append(empleado_id)
                                                else:
                                                    empleados_unicos.add(empleado_id)
                                            
                                            if empleados_duplicados:
                                                print(f"--- (generar_malla_turnos) ⚠️ ADVERTENCIA: Se encontraron {len(empleados_duplicados)} empleados duplicados después del pivot: {empleados_duplicados}")
                                                # Eliminar duplicados manteniendo el último
                                                asignaciones_pivotado_unicos = {}
                                                for asignacion in asignaciones_pivotado:
                                                    empleado_id = asignacion.get('Empleado')
                                                    asignaciones_pivotado_unicos[empleado_id] = asignacion
                                                asignaciones_pivotado = list(asignaciones_pivotado_unicos.values())
                                                print(f"--- (generar_malla_turnos) ✅ Duplicados eliminados. Total empleados únicos: {len(asignaciones_pivotado)}")
                                            
                                            # Limpiar valores: convertir None explícitos y asegurar que los turnos sean strings válidos
                                            for asignacion in asignaciones_pivotado:
                                                for key, value in asignacion.items():
                                                    if pd.isna(value) or value is None or (isinstance(value, float) and pd.isna(value)):
                                                        asignacion[key] = None
                                                    elif isinstance(value, str) and (value.lower() == 'none' or value.lower() == 'nan'):
                                                        asignacion[key] = None
                                                    elif value is not None:
                                                        # Asegurar que los turnos sean strings
                                                        asignacion[key] = str(value)
                                            
                                            print(f"--- (generar_malla_turnos) ✅ Malla completa re-pivoteada: {len(asignaciones_pivotado)} empleados")
                                            print(f"--- (generar_malla_turnos) Fechas en malla completa: {len(columnas_fechas_ordenadas)} días")
                                            if asignaciones_pivotado:
                                                print(f"--- (generar_malla_turnos) DEBUG: Primera asignación completa muestra {len([k for k in asignaciones_pivotado[0].keys() if k not in ['Empleado', 'NombreEmpleado', 'Cargo']])} fechas")
                                                print(f"--- (generar_malla_turnos) DEBUG: Ejemplo de asignación completa: Empleado={asignaciones_pivotado[0].get('Empleado')}, Nombre={asignaciones_pivotado[0].get('NombreEmpleado')}")
                                        else:
                                            print("--- (generar_malla_turnos) ⚠️ No se generaron asignaciones especiales")
                                        
                                        # Procesar ausencias después de días especiales (si se procesaron)
                                        # Las ausencias se procesan aquí si hay días especiales
                                    else:
                                        print("--- (generar_malla_turnos) ℹ️ No hay días especiales en el período, no se requiere asignación")
                                        
                                        # Procesar ausencias cuando no hay días especiales
                                        if df_malla is not None and not df_malla.empty:
                                            print("\n--- (generar_malla_turnos) Procesando ausencias (VAC, INC, LIC)...")
                                            
                                            # Generar todas las fechas del período
                                            fecha_inicio_dt = datetime.strptime(fecha_inicio, '%Y-%m-%d')
                                            fecha_fin_dt = datetime.strptime(fecha_fin, '%Y-%m-%d')
                                            
                                            asignaciones_ausencias = []
                                            
                                            # Procesar empleados en vacaciones
                                            if empleados_vac:
                                                print(f"--- (generar_malla_turnos) Procesando {len(empleados_vac)} empleados en vacaciones...")
                                                for emp_vac in empleados_vac:
                                                    empleado_id = int(emp_vac.get('id', 0))
                                                    if empleado_id > 0:
                                                        fecha_actual = fecha_inicio_dt
                                                        while fecha_actual <= fecha_fin_dt:
                                                            fecha_str = fecha_actual.strftime('%Y-%m-%d')
                                                            asignaciones_ausencias.append({
                                                                'Día': fecha_str,
                                                                'Turno': 'VAC',
                                                                'Empleado': empleado_id
                                                            })
                                                            fecha_actual += timedelta(days=1)
                                            
                                            # Procesar empleados en incapacidades
                                            if empleados_inc:
                                                print(f"--- (generar_malla_turnos) Procesando {len(empleados_inc)} empleados en incapacidades...")
                                                for emp_inc in empleados_inc:
                                                    empleado_id = int(emp_inc.get('id', 0))
                                                    if empleado_id > 0:
                                                        fecha_actual = fecha_inicio_dt
                                                        while fecha_actual <= fecha_fin_dt:
                                                            fecha_str = fecha_actual.strftime('%Y-%m-%d')
                                                            asignaciones_ausencias.append({
                                                                'Día': fecha_str,
                                                                'Turno': 'INC',
                                                                'Empleado': empleado_id
                                                            })
                                                            fecha_actual += timedelta(days=1)
                                            
                                            # Procesar empleados en licencias
                                            if empleados_lic:
                                                print(f"--- (generar_malla_turnos) Procesando {len(empleados_lic)} empleados en licencias...")
                                                for emp_lic in empleados_lic:
                                                    empleado_id = int(emp_lic.get('id', 0))
                                                    if empleado_id > 0:
                                                        fecha_actual = fecha_inicio_dt
                                                        while fecha_actual <= fecha_fin_dt:
                                                            fecha_str = fecha_actual.strftime('%Y-%m-%d')
                                                            asignaciones_ausencias.append({
                                                                'Día': fecha_str,
                                                                'Turno': 'LIC',
                                                                'Empleado': empleado_id
                                                            })
                                                            fecha_actual += timedelta(days=1)
                                            
                                            # Concatenar ausencias con malla (las ausencias tienen prioridad)
                                            if asignaciones_ausencias:
                                                print(f"--- (generar_malla_turnos) ✅ Total asignaciones de ausencias creadas: {len(asignaciones_ausencias)}")
                                                df_ausencias = pd.DataFrame(asignaciones_ausencias)
                                                
                                                # Concatenar: regulares + ausencias (las ausencias tienen prioridad)
                                                print("--- (generar_malla_turnos) Concatenando ausencias con malla...")
                                                df_malla = pd.concat([df_malla, df_ausencias], ignore_index=True)
                                                
                                                # Ordenar por fecha, empleado y prioridad (VAC/INC/LIC tienen prioridad)
                                                # Crear columna de prioridad: VAC/INC/LIC = 1, otros = 2
                                                def obtener_prioridad(turno):
                                                    turno_upper = str(turno).upper() if turno else ''
                                                    if turno_upper in ['VAC', 'INC', 'LIC']:
                                                        return 1
                                                    return 2
                                                
                                                df_malla['prioridad'] = df_malla['Turno'].apply(obtener_prioridad)
                                                df_malla = df_malla.sort_values(['Día', 'Empleado', 'prioridad'], ascending=[True, True, True]).reset_index(drop=True)
                                                
                                                # Eliminar duplicados manteniendo las ausencias (keep='first' porque las ausencias tienen prioridad menor = 1)
                                                antes_duplicados = len(df_malla)
                                                df_malla = df_malla.drop_duplicates(subset=['Día', 'Empleado'], keep='first')
                                                duplicados_eliminados = antes_duplicados - len(df_malla)
                                                if duplicados_eliminados > 0:
                                                    print(f"--- (generar_malla_turnos) ⚠️ Se eliminaron {duplicados_eliminados} asignaciones duplicadas (las ausencias tienen prioridad)")
                                                
                                                # Eliminar columna de prioridad
                                                df_malla = df_malla.drop(columns=['prioridad'])
                                                
                                                print(f"--- (generar_malla_turnos) ✅ Malla completa (regulares + ausencias): {len(df_malla)} asignaciones")
                                                
                                                # Re-pivotar después de agregar ausencias
                                                print("--- (generar_malla_turnos) Re-pivoteando malla con ausencias...")
                                                
                                                # Obtener IDs de empleados únicos del df_malla completo
                                                empleados_ids = df_malla['Empleado'].unique().tolist()
                                                empleados_ids_int = [int(emp) for emp in empleados_ids]
                                                
                                                # Obtener nombres y cargos de empleados desde la base de datos
                                                empleados_info = {}
                                                try:
                                                    empleados_queryset = Empleado.objects.filter(
                                                        cod_empleado__in=empleados_ids_int
                                                    ).values('cod_empleado', 'nombre_empleado', 'cargo')
                                                    
                                                    for emp in empleados_queryset:
                                                        empleados_info[int(emp['cod_empleado'])] = {
                                                            'nombre': emp['nombre_empleado'],
                                                            'cargo': emp['cargo']
                                                        }
                                                except Exception as e:
                                                    print(f"--- (generar_malla_turnos) ⚠️ ERROR al obtener información de empleados: {str(e)}")
                                                
                                                # Pivotar el DataFrame completo
                                                df_malla_pivotado = df_malla.pivot_table(
                                                    index='Empleado',
                                                    columns='Día',
                                                    values='Turno',
                                                    aggfunc='first'
                                                ).reset_index()
                                                
                                                # Agregar columnas NombreEmpleado y Cargo
                                                df_malla_pivotado['NombreEmpleado'] = df_malla_pivotado['Empleado'].apply(
                                                    lambda x: empleados_info.get(int(x), {}).get('nombre', '') if int(x) in empleados_info else ''
                                                )
                                                df_malla_pivotado['Cargo'] = df_malla_pivotado['Empleado'].apply(
                                                    lambda x: empleados_info.get(int(x), {}).get('cargo', cargo) if int(x) in empleados_info else cargo
                                                )
                                                
                                                # Reordenar columnas
                                                columnas_fijas = ['Empleado', 'NombreEmpleado', 'Cargo']
                                                columnas_fechas = [col for col in df_malla_pivotado.columns if col not in columnas_fijas]
                                                
                                                def ordenar_fecha(fecha_str):
                                                    try:
                                                        return datetime.strptime(fecha_str, '%Y-%m-%d')
                                                    except (ValueError, TypeError):
                                                        return datetime.min
                                                
                                                columnas_fechas_ordenadas = sorted(columnas_fechas, key=ordenar_fecha)
                                                columnas_finales = columnas_fijas + columnas_fechas_ordenadas
                                                df_malla_pivotado = df_malla_pivotado[columnas_finales]
                                                
                                                # Reemplazar NaN con None para JSON
                                                df_malla_pivotado = df_malla_pivotado.where(pd.notna(df_malla_pivotado), None)
                                                
                                                # Convertir Empleado a int para consistencia
                                                df_malla_pivotado['Empleado'] = df_malla_pivotado['Empleado'].astype(int)
                                                
                                                # Convertir a lista de diccionarios
                                                asignaciones_pivotado = df_malla_pivotado.to_dict('records')
                                                
                                                # Limpiar valores
                                                for asignacion in asignaciones_pivotado:
                                                    for key, value in asignacion.items():
                                                        if pd.isna(value) or value is None or (isinstance(value, float) and pd.isna(value)):
                                                            asignacion[key] = None
                                                        elif isinstance(value, str) and (value.lower() == 'none' or value.lower() == 'nan'):
                                                            asignacion[key] = None
                                                        elif value is not None:
                                                            asignacion[key] = str(value)
                                                
                                                print(f"--- (generar_malla_turnos) ✅ Malla con ausencias re-pivoteada: {len(asignaciones_pivotado)} empleados")
                                                
                                                # Debug: verificar que las ausencias se mantuvieron después del pivot
                                                if empleados_inc:
                                                    for emp_inc in empleados_inc[:1]:  # Solo el primero para debug
                                                        empleado_id = int(emp_inc.get('id', 0))
                                                        if empleado_id > 0:
                                                            emp_en_resultado = next((e for e in asignaciones_pivotado if e.get('Empleado') == empleado_id), None)
                                                            if emp_en_resultado:
                                                                fecha_cols = [col for col in emp_en_resultado.keys() if col not in ['Empleado', 'NombreEmpleado', 'Cargo']]
                                                                inc_count = sum(1 for col in fecha_cols if str(emp_en_resultado.get(col, '')).upper() == 'INC')
                                                                print(f"--- (generar_malla_turnos) DEBUG: Después del pivot, empleado {empleado_id} tiene {inc_count} fechas con INC de {len(fecha_cols)} totales")
                                                                if inc_count == 0:
                                                                    print(f"--- (generar_malla_turnos) ⚠️ ERROR: Empleado {empleado_id} debería tener INC pero no aparece en el resultado")
                                                            else:
                                                                print(f"--- (generar_malla_turnos) ⚠️ ERROR: Empleado {empleado_id} no encontrado en asignaciones_pivotado")
                                            else:
                                                print("--- (generar_malla_turnos) ℹ️ No hay ausencias para procesar")
                                except Exception as e:
                                    print(f"--- (generar_malla_turnos) ❌ ERROR al asignar días especiales: {str(e)}")
                                    import traceback
                                    print(f"--- (generar_malla_turnos) Traceback: {traceback.format_exc()}")
                                    # Continuar sin días especiales si hay error
                            else:
                                if not turnos_finesemana:
                                    print("--- (generar_malla_turnos) ℹ️ No se proporcionó configuración de turnos_finesemana, omitiendo asignación de días especiales")
                                elif not horarios_turnos:
                                    print("--- (generar_malla_turnos) ℹ️ No se pudieron cargar horarios_turnos, omitiendo asignación de días especiales")
                                elif not dias_festivos:
                                    print("--- (generar_malla_turnos) ℹ️ No hay días festivos configurados, omitiendo asignación de días especiales")
                                
                                # Procesar ausencias cuando no se procesan días especiales
                                if df_malla is not None and not df_malla.empty:
                                    print("\n--- (generar_malla_turnos) Procesando ausencias (VAC, INC, LIC)...")
                                    
                                    # Generar todas las fechas del período
                                    fecha_inicio_dt = datetime.strptime(fecha_inicio, '%Y-%m-%d')
                                    fecha_fin_dt = datetime.strptime(fecha_fin, '%Y-%m-%d')
                                    
                                    asignaciones_ausencias = []
                                    
                                    # Procesar empleados en vacaciones
                                    if empleados_vac:
                                        print(f"--- (generar_malla_turnos) Procesando {len(empleados_vac)} empleados en vacaciones...")
                                        for emp_vac in empleados_vac:
                                            empleado_id = int(emp_vac.get('id', 0))
                                            if empleado_id > 0:
                                                fecha_actual = fecha_inicio_dt
                                                while fecha_actual <= fecha_fin_dt:
                                                    fecha_str = fecha_actual.strftime('%Y-%m-%d')
                                                    asignaciones_ausencias.append({
                                                        'Día': fecha_str,
                                                        'Turno': 'VAC',
                                                        'Empleado': empleado_id
                                                    })
                                                    fecha_actual += timedelta(days=1)
                                    
                                    # Procesar empleados en incapacidades
                                    if empleados_inc:
                                        print(f"--- (generar_malla_turnos) Procesando {len(empleados_inc)} empleados en incapacidades...")
                                        for emp_inc in empleados_inc:
                                            empleado_id = int(emp_inc.get('id', 0))
                                            if empleado_id > 0:
                                                fecha_actual = fecha_inicio_dt
                                                while fecha_actual <= fecha_fin_dt:
                                                    fecha_str = fecha_actual.strftime('%Y-%m-%d')
                                                    asignaciones_ausencias.append({
                                                        'Día': fecha_str,
                                                        'Turno': 'INC',
                                                        'Empleado': empleado_id
                                                    })
                                                    fecha_actual += timedelta(days=1)
                                    
                                    # Procesar empleados en licencias
                                    if empleados_lic:
                                        print(f"--- (generar_malla_turnos) Procesando {len(empleados_lic)} empleados en licencias...")
                                        for emp_lic in empleados_lic:
                                            empleado_id = int(emp_lic.get('id', 0))
                                            if empleado_id > 0:
                                                fecha_actual = fecha_inicio_dt
                                                while fecha_actual <= fecha_fin_dt:
                                                    fecha_str = fecha_actual.strftime('%Y-%m-%d')
                                                    asignaciones_ausencias.append({
                                                        'Día': fecha_str,
                                                        'Turno': 'LIC',
                                                        'Empleado': empleado_id
                                                    })
                                                    fecha_actual += timedelta(days=1)
                                    
                                    # Concatenar ausencias con malla (las ausencias tienen prioridad)
                                    if asignaciones_ausencias:
                                        print(f"--- (generar_malla_turnos) ✅ Total asignaciones de ausencias creadas: {len(asignaciones_ausencias)}")
                                        df_ausencias = pd.DataFrame(asignaciones_ausencias)
                                        
                                        # Concatenar: regulares + ausencias (las ausencias tienen prioridad)
                                        print("--- (generar_malla_turnos) Concatenando ausencias con malla...")
                                        df_malla = pd.concat([df_malla, df_ausencias], ignore_index=True)
                                        
                                        # Ordenar por fecha, empleado y prioridad (VAC/INC/LIC tienen prioridad)
                                        # Crear columna de prioridad: VAC/INC/LIC = 1, otros = 2
                                        def obtener_prioridad(turno):
                                            turno_upper = str(turno).upper() if turno else ''
                                            if turno_upper in ['VAC', 'INC', 'LIC']:
                                                return 1
                                            return 2
                                        
                                        df_malla['prioridad'] = df_malla['Turno'].apply(obtener_prioridad)
                                        df_malla = df_malla.sort_values(['Día', 'Empleado', 'prioridad'], ascending=[True, True, True]).reset_index(drop=True)
                                        
                                        # Eliminar duplicados manteniendo las ausencias (keep='first' porque las ausencias tienen prioridad menor = 1)
                                        antes_duplicados = len(df_malla)
                                        df_malla = df_malla.drop_duplicates(subset=['Día', 'Empleado'], keep='first')
                                        duplicados_eliminados = antes_duplicados - len(df_malla)
                                        if duplicados_eliminados > 0:
                                            print(f"--- (generar_malla_turnos) ⚠️ Se eliminaron {duplicados_eliminados} asignaciones duplicadas (las ausencias tienen prioridad)")
                                        
                                        # Eliminar columna de prioridad
                                        df_malla = df_malla.drop(columns=['prioridad'])
                                        
                                        print(f"--- (generar_malla_turnos) ✅ Malla completa (regulares + ausencias): {len(df_malla)} asignaciones")
                                        
                                        # Re-pivotar después de agregar ausencias
                                        print("--- (generar_malla_turnos) Re-pivoteando malla con ausencias...")
                                        
                                        # Obtener IDs de empleados únicos del df_malla completo
                                        empleados_ids = df_malla['Empleado'].unique().tolist()
                                        empleados_ids_int = [int(emp) for emp in empleados_ids]
                                        
                                        # Obtener nombres y cargos de empleados desde la base de datos
                                        empleados_info = {}
                                        try:
                                            empleados_queryset = Empleado.objects.filter(
                                                cod_empleado__in=empleados_ids_int
                                            ).values('cod_empleado', 'nombre_empleado', 'cargo')
                                            
                                            for emp in empleados_queryset:
                                                empleados_info[int(emp['cod_empleado'])] = {
                                                    'nombre': emp['nombre_empleado'],
                                                    'cargo': emp['cargo']
                                                }
                                        except Exception as e:
                                            print(f"--- (generar_malla_turnos) ⚠️ ERROR al obtener información de empleados: {str(e)}")
                                        
                                        # Pivotar el DataFrame completo
                                        df_malla_pivotado = df_malla.pivot_table(
                                            index='Empleado',
                                            columns='Día',
                                            values='Turno',
                                            aggfunc='first'
                                        ).reset_index()
                                        
                                        # Agregar columnas NombreEmpleado y Cargo
                                        df_malla_pivotado['NombreEmpleado'] = df_malla_pivotado['Empleado'].apply(
                                            lambda x: empleados_info.get(int(x), {}).get('nombre', '') if int(x) in empleados_info else ''
                                        )
                                        df_malla_pivotado['Cargo'] = df_malla_pivotado['Empleado'].apply(
                                            lambda x: empleados_info.get(int(x), {}).get('cargo', cargo) if int(x) in empleados_info else cargo
                                        )
                                        
                                        # Reordenar columnas
                                        columnas_fijas = ['Empleado', 'NombreEmpleado', 'Cargo']
                                        columnas_fechas = [col for col in df_malla_pivotado.columns if col not in columnas_fijas]
                                        
                                        def ordenar_fecha(fecha_str):
                                            try:
                                                return datetime.strptime(fecha_str, '%Y-%m-%d')
                                            except (ValueError, TypeError):
                                                return datetime.min
                                        
                                        columnas_fechas_ordenadas = sorted(columnas_fechas, key=ordenar_fecha)
                                        columnas_finales = columnas_fijas + columnas_fechas_ordenadas
                                        df_malla_pivotado = df_malla_pivotado[columnas_finales]
                                        
                                        # Reemplazar NaN con None para JSON
                                        df_malla_pivotado = df_malla_pivotado.where(pd.notna(df_malla_pivotado), None)
                                        
                                        # Convertir Empleado a int para consistencia
                                        df_malla_pivotado['Empleado'] = df_malla_pivotado['Empleado'].astype(int)
                                        
                                        # Convertir a lista de diccionarios
                                        asignaciones_pivotado = df_malla_pivotado.to_dict('records')
                                        
                                        # Limpiar valores
                                        for asignacion in asignaciones_pivotado:
                                            for key, value in asignacion.items():
                                                if pd.isna(value) or value is None or (isinstance(value, float) and pd.isna(value)):
                                                    asignacion[key] = None
                                                elif isinstance(value, str) and (value.lower() == 'none' or value.lower() == 'nan'):
                                                    asignacion[key] = None
                                                elif value is not None:
                                                    asignacion[key] = str(value)
                                        
                                        print(f"--- (generar_malla_turnos) ✅ Malla con ausencias re-pivoteada: {len(asignaciones_pivotado)} empleados")
                                    else:
                                        print("--- (generar_malla_turnos) ℹ️ No hay ausencias para procesar")
                        else:
                            print("--- (generar_malla_turnos) ⚠️ df_malla está vacío o es None")
                            
                            # Si df_malla está vacío pero hay histórico, usar el histórico para crear asignaciones_pivotado
                            if df_historico is not None and not df_historico.empty:
                                print("--- (generar_malla_turnos) Usando histórico para crear asignaciones_pivotado...")
                                
                                # Normalizar columnas del histórico si es necesario
                                df_historico_normalizado = df_historico.copy()
                                if 'fecha' in df_historico_normalizado.columns:
                                    df_historico_normalizado['Día'] = pd.to_datetime(df_historico_normalizado['fecha']).dt.strftime('%Y-%m-%d')
                                if 'turno' in df_historico_normalizado.columns:
                                    df_historico_normalizado['Turno'] = df_historico_normalizado['turno']
                                if 'empleado_id' in df_historico_normalizado.columns:
                                    df_historico_normalizado['Empleado'] = df_historico_normalizado['empleado_id']
                                
                                # Seleccionar solo las columnas necesarias
                                columnas_necesarias = ['Día', 'Turno', 'Empleado']
                                columnas_disponibles = [col for col in columnas_necesarias if col in df_historico_normalizado.columns]
                                if len(columnas_disponibles) == 3:
                                    df_historico_para_pivot = df_historico_normalizado[columnas_disponibles].copy()
                                    
                                    # Obtener IDs de empleados únicos del histórico
                                    empleados_ids = df_historico_para_pivot['Empleado'].unique().tolist()
                                    empleados_ids_int = [int(emp) for emp in empleados_ids]
                                    
                                    # Obtener nombres y cargos de empleados desde la base de datos
                                    empleados_info = {}
                                    try:
                                        empleados_queryset = Empleado.objects.filter(
                                            cod_empleado__in=empleados_ids_int
                                        ).values('cod_empleado', 'nombre_empleado', 'cargo')
                                        
                                        for emp in empleados_queryset:
                                            empleados_info[int(emp['cod_empleado'])] = {
                                                'nombre': emp['nombre_empleado'],
                                                'cargo': emp['cargo']
                                            }
                                        
                                        print(f"--- (generar_malla_turnos) Información de empleados obtenida: {len(empleados_info)} empleados")
                                    except Exception as e:
                                        print(f"--- (generar_malla_turnos) ⚠️ ERROR al obtener información de empleados: {str(e)}")
                                    
                                    # Pivotar el histórico
                                    df_malla_pivotado = df_historico_para_pivot.pivot_table(
                                        index='Empleado',
                                        columns='Día',
                                        values='Turno',
                                        aggfunc='first'
                                    ).reset_index()
                                    
                                    # Agregar columnas NombreEmpleado y Cargo
                                    df_malla_pivotado['NombreEmpleado'] = df_malla_pivotado['Empleado'].apply(
                                        lambda x: empleados_info.get(int(x), {}).get('nombre', '') if int(x) in empleados_info else ''
                                    )
                                    df_malla_pivotado['Cargo'] = df_malla_pivotado['Empleado'].apply(
                                        lambda x: empleados_info.get(int(x), {}).get('cargo', cargo) if int(x) in empleados_info else cargo
                                    )
                                    
                                    # Reordenar columnas
                                    columnas_fijas = ['Empleado', 'NombreEmpleado', 'Cargo']
                                    columnas_fechas = [col for col in df_malla_pivotado.columns if col not in columnas_fijas]
                                    
                                    def ordenar_fecha(fecha_str):
                                        try:
                                            return datetime.strptime(fecha_str, '%Y-%m-%d')
                                        except (ValueError, TypeError):
                                            return datetime.min
                                    
                                    columnas_fechas_ordenadas = sorted(columnas_fechas, key=ordenar_fecha)
                                    columnas_finales = columnas_fijas + columnas_fechas_ordenadas
                                    df_malla_pivotado = df_malla_pivotado[columnas_finales]
                                    
                                    # Reemplazar NaN con None para JSON
                                    df_malla_pivotado = df_malla_pivotado.where(pd.notna(df_malla_pivotado), None)
                                    
                                    # Convertir Empleado a int para consistencia
                                    df_malla_pivotado['Empleado'] = df_malla_pivotado['Empleado'].astype(int)
                                    
                                    # Convertir a lista de diccionarios
                                    asignaciones_pivotado = df_malla_pivotado.to_dict('records')
                                    
                                    # Limpiar valores
                                    for asignacion in asignaciones_pivotado:
                                        for key, value in asignacion.items():
                                            if pd.isna(value) or value is None or (isinstance(value, float) and pd.isna(value)):
                                                asignacion[key] = None
                                            elif isinstance(value, str) and (value.lower() == 'none' or value.lower() == 'nan'):
                                                asignacion[key] = None
                                            elif value is not None:
                                                asignacion[key] = str(value)
                                    
                                    print(f"--- (generar_malla_turnos) ✅ Histórico convertido a formato pivotado: {len(asignaciones_pivotado)} empleados")
                                    print(f"--- (generar_malla_turnos) Fechas en histórico: {len(columnas_fechas_ordenadas)} días")
                                else:
                                    print(f"--- (generar_malla_turnos) ⚠️ El histórico no tiene las columnas necesarias para pivotar")
                            else:
                                print("--- (generar_malla_turnos) ⚠️ No hay histórico disponible para usar")
                    else:
                        print(f"--- (generar_malla_turnos) ⚠️ No se pudo generar la malla: {resultado_calculo.get('error', 'Error desconocido')}")
                        
                except Exception as e:
                    print(f"--- (generar_malla_turnos) ❌ ERROR al calcular malla: {str(e)}")
                    import traceback
                    print(f"--- (generar_malla_turnos) Traceback: {traceback.format_exc()}")
            else:
                print("\n--- (generar_malla_turnos) ❌ ERROR: Faltan datos necesarios para calcular la malla")
                if not turnos:
                    print("--- (generar_malla_turnos) ❌ FALTA: turnos no proporcionado o está vacío")
                    print(f"--- (generar_malla_turnos) DEBUG: turnos = {turnos} (tipo: {type(turnos)})")
                if not secuencia:
                    print("--- (generar_malla_turnos) ❌ FALTA: secuencia no proporcionada o está vacía")
                    print(f"--- (generar_malla_turnos) DEBUG: secuencia = {secuencia} (tipo: {type(secuencia)})")
                if not lista_empleados_calcular:
                    print("--- (generar_malla_turnos) ❌ FALTA: lista_empleados_calcular está vacía")
                    print(f"--- (generar_malla_turnos) DEBUG: lista_empleados_calcular = {lista_empleados_calcular} (tipo: {type(lista_empleados_calcular)})")
        else:
            print("--- (generar_malla_turnos) ⚠️ No se puede calcular malla: escenario no disponible")
        
        print("="*80 + "\n")

        # ========================================================================
        

        
        # Retornar respuesta de éxito básica
        print(f"\n--- (generar_malla_turnos) DEBUG: Preparando respuesta JSON")
        print(f"--- (generar_malla_turnos) DEBUG: asignaciones_pivotado tiene {len(asignaciones_pivotado)} elementos")
        print(f"--- (generar_malla_turnos) DEBUG: malla_generada = {malla_generada}")
        
        # Obtener logs capturados
        logs_capturados = logger.get_logs() if logger else {}
        
        # Debug: verificar que los logs se estén capturando
        print(f"--- (generar_malla_turnos) Logs capturados: {len(logs_capturados.get('scoring', []))} scoring, {len(logs_capturados.get('dias_regulares', []))} regulares, {len(logs_capturados.get('dias_especiales', []))} especiales, {len(logs_capturados.get('general', []))} general")
        
        # Construir mensaje con información de errores si existen
        mensaje = 'Datos recibidos correctamente'
        if malla_generada:
            mensaje = f'Malla de turnos generada exitosamente con {len(asignaciones_pivotado)} asignaciones.'
        if errores_asignacion:
            mensaje += f' ⚠️ Se encontraron {len(errores_asignacion)} errores de asignación.'
        
        respuesta = {
            'success': True,
            'mensaje': mensaje,
            'fecha_inicio': fecha_inicio,
            'fecha_fin': fecha_fin,
            'periodo_id': periodo_id,
            'total_empleados_calcular': len(lista_empleados_calcular),
            'total_empleados_vac': len(empleados_vac),
            'total_empleados_inc': len(empleados_inc),
            'total_empleados_lic': len(empleados_lic),
            'total_empleados_restricciones': len(empleados_restricciones),
            'historico_encontrado': len(asignaciones_historicas_list) if asignaciones_historicas_list else 0,
            'historico_procesado': df_historico_procesado is not None and not df_historico_procesado.empty if df_historico_procesado is not None else False,
            'semanas_procesadas': len(df_historico_procesado.columns) - 3 if df_historico_procesado is not None and not df_historico_procesado.empty else 0,
            'grupo': grupo,
            'cargo': cargo,
            'malla_generada': malla_generada,
            'asignaciones': asignaciones_pivotado,
            'total_asignaciones': len(asignaciones_pivotado),
            'logs': logs_capturados,
            'errores': errores_asignacion,
            'tiene_errores': len(errores_asignacion) > 0
        }
        
        print(f"--- (generar_malla_turnos) DEBUG: Respuesta preparada con {len(respuesta.get('asignaciones', []))} asignaciones")
        print(f"--- (generar_malla_turnos) DEBUG: Total errores: {len(errores_asignacion)}")
        print(f"--- (generar_malla_turnos) DEBUG: Tiene errores: {respuesta.get('tiene_errores')}")
        
        # Agregar información del escenario si está disponible
        if escenario_periodo:
            respuesta['escenario'] = escenario_periodo.get('escenario')
            respuesta['escenario_descripcion'] = escenario_periodo.get('descripcion')
            respuesta['ultimo_dia_historico'] = escenario_periodo.get('ultimo_dia_historico')
            respuesta['primer_dia_nueva'] = escenario_periodo.get('primer_dia_nueva')
        
        return JsonResponse(respuesta)
    
    except json.JSONDecodeError:
        return JsonResponse({'error': 'Error al decodificar JSON'}, status=400)
    except ValueError as e:
        # Capturar errores de validación de días especiales
        print(f'ERROR de validación en generar_malla_turnos: {str(e)}')
        return JsonResponse({
            'success': False,
            'error': str(e),
            'mensaje': str(e)
        }, status=400)
    except Exception as e:
        import traceback
        print(f'ERROR en generar_malla_turnos: {str(e)}')
        print(traceback.format_exc())
        return JsonResponse({
            'error': f'Error al generar malla: {str(e)}',
            'traceback': traceback.format_exc()
        }, status=500)


def guardar_malla_completa(request):
    """
    Genera un archivo Excel con todas las asignaciones de todos los períodos calculados.
    Crea una hoja por cada grupo (todos los cargos del mismo grupo en la misma hoja).
    Formato: Empleado, NombreEmpleado, Cargo, y columnas de fechas.
    
    Recibe:
    - fecha_inicio: fecha de inicio del rango completo
    - fecha_fin: fecha de fin del rango completo
    - asignaciones: array con todas las asignaciones de todos los períodos
        Cada asignación tiene: empleado_id, nombre_empleado, cargo, fecha, turno, grupo
    - nombre_malla: nombre descriptivo para la malla (opcional)
    
    Retorna:
    - Archivo Excel para descarga (una hoja por grupo)
    """
    if request.method != 'POST':
        return JsonResponse({'error': 'Método no permitido'}, status=405)
    
    try:
        # Obtener datos del request
        data = json.loads(request.body)
        
        fecha_inicio = data.get('fecha_inicio', '')
        fecha_fin = data.get('fecha_fin', '')
        asignaciones = data.get('asignaciones', [])
        nombre_malla = data.get('nombre_malla', '')
        
        # Validar datos básicos
        if not fecha_inicio or not fecha_fin:
            return JsonResponse({'error': 'Fechas de inicio y fin son requeridas'}, status=400)
        
        if not asignaciones or len(asignaciones) == 0:
            return JsonResponse({'error': 'No hay asignaciones para exportar'}, status=400)
        
        # Convertir fechas
        try:
            fecha_inicio_dt = datetime.strptime(fecha_inicio, '%Y-%m-%d').date()
            fecha_fin_dt = datetime.strptime(fecha_fin, '%Y-%m-%d').date()
        except ValueError as e:
            return JsonResponse({'error': f'Formato de fecha inválido: {str(e)}'}, status=400)
        
        # Generar nombre de archivo si no se proporciona
        if not nombre_malla:
            nombre_malla = f'Malla {fecha_inicio} - {fecha_fin}'
        
        # Generar todas las fechas del rango
        fechas_rango = []
        fecha_actual = fecha_inicio_dt
        while fecha_actual <= fecha_fin_dt:
            fechas_rango.append(fecha_actual.strftime('%Y-%m-%d'))
            fecha_actual += timedelta(days=1)
        
        # Función para normalizar grupo
        def normalizar_grupo(grupo_str):
            if not grupo_str:
                return 'Sin Grupo'
            grupo_str = str(grupo_str).strip()
            if grupo_str == 'Programación':
                return 'Programacion'
            elif grupo_str.lower() == 'its':
                return 'ITS'
            return grupo_str
        
        # Agrupar asignaciones por grupo (todos los cargos del mismo grupo en la misma hoja)
        asignaciones_por_grupo = {}
        asignaciones_procesadas = 0
        asignaciones_con_error = 0
        
        for asignacion in asignaciones:
            try:
                # Obtener grupo de la asignación (ahora viene en cada asignación)
                grupo_asignacion = asignacion.get('grupo', '')
                if not grupo_asignacion:
                    # Si no tiene grupo, usar un grupo por defecto
                    grupo_asignacion = 'Sin Grupo'
                
                grupo_normalizado = normalizar_grupo(grupo_asignacion)
                
                cargo = str(asignacion.get('cargo', '')).strip()
                if not cargo:
                    asignaciones_con_error += 1
                    continue
                
                if grupo_normalizado not in asignaciones_por_grupo:
                    asignaciones_por_grupo[grupo_normalizado] = {}
                
                empleado_id = str(asignacion.get('empleado_id', ''))
                nombre_empleado = str(asignacion.get('nombre_empleado', '')).strip()
                fecha = asignacion.get('fecha', '')
                turno = str(asignacion.get('turno', 'DES')).strip()
                
                # Crear clave única para el empleado (incluyendo cargo para diferenciar empleados con mismo ID pero diferente cargo)
                empleado_key = f"{empleado_id}_{nombre_empleado}_{cargo}"
                
                if empleado_key not in asignaciones_por_grupo[grupo_normalizado]:
                    asignaciones_por_grupo[grupo_normalizado][empleado_key] = {
                        'Empleado': empleado_id,
                        'NombreEmpleado': nombre_empleado,
                        'Cargo': cargo
                    }
                
                # Agregar turno para la fecha
                if fecha:
                    asignaciones_por_grupo[grupo_normalizado][empleado_key][fecha] = turno
                
                asignaciones_procesadas += 1
            except Exception as e:
                print(f'Error procesando asignación: {asignacion}, error: {str(e)}')
                asignaciones_con_error += 1
                continue
        
        # Validar que haya asignaciones procesadas
        if len(asignaciones_por_grupo) == 0:
            return JsonResponse({
                'error': 'No se pudo procesar ninguna asignación. Verifique que las asignaciones tengan grupo y cargo válidos.'
            }, status=400)
        
        print(f'Procesadas {asignaciones_procesadas} asignaciones, {asignaciones_con_error} con errores, {len(asignaciones_por_grupo)} grupos encontrados')
        
        # Crear archivo Excel temporal
        tmp_file_path = None
        try:
            with tempfile.NamedTemporaryFile(delete=False, suffix='.xlsx') as tmp_file:
                tmp_file_path = tmp_file.name
            
            # Crear Excel con una hoja por cada grupo (todos los cargos del mismo grupo en la misma hoja)
            with pd.ExcelWriter(tmp_file_path, engine='openpyxl') as writer:
                for grupo_normalizado, empleados_dict in asignaciones_por_grupo.items():
                    # Convertir diccionario de empleados a lista de filas
                    filas = []
                    for empleado_key, empleado_data in empleados_dict.items():
                        fila = {
                            'Empleado': empleado_data['Empleado'],
                            'NombreEmpleado': empleado_data['NombreEmpleado'],
                            'Cargo': empleado_data['Cargo']
                        }
                        
                        # Agregar turnos para cada fecha del rango
                        for fecha in fechas_rango:
                            # Formatear fecha como DD/MM/YYYY para las columnas
                            fecha_dt = datetime.strptime(fecha, '%Y-%m-%d')
                            fecha_columna = fecha_dt.strftime('%d/%m/%Y')
                            fila[fecha_columna] = empleado_data.get(fecha, 'DES')
                        
                        filas.append(fila)
                    
                    # Crear DataFrame
                    df = pd.DataFrame(filas)
                    
                    # Ordenar por Cargo y luego por Empleado
                    df = df.sort_values(['Cargo', 'Empleado'])
                    
                    # Limpiar nombre de hoja (máximo 31 caracteres, sin caracteres inválidos)
                    nombre_hoja = grupo_normalizado[:31].replace('/', '_').replace('\\', '_').replace('?', '_').replace('*', '_').replace('[', '_').replace(']', '_').replace(':', '_')
                    
                    # Escribir hoja
                    df.to_excel(writer, sheet_name=nombre_hoja, index=False)
            
            # Aplicar formato al archivo Excel
            workbook = load_workbook(tmp_file_path)
            
            # Definir estilos
            header_fill = PatternFill(start_color='366092', end_color='366092', fill_type='solid')
            header_font = Font(bold=True, color='FFFFFF', size=11)
            border_style = Border(
                left=Side(style='thin', color='000000'),
                right=Side(style='thin', color='000000'),
                top=Side(style='thin', color='000000'),
                bottom=Side(style='thin', color='000000')
            )
            fill_light = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')
            fill_white = PatternFill(start_color='FFFFFF', end_color='FFFFFF', fill_type='solid')
            center_alignment = Alignment(horizontal='center', vertical='center')
            left_alignment = Alignment(horizontal='left', vertical='center')
            
            # Definir colores por jornada
            colores_jornada = {
                'noche': PatternFill(start_color='1F4E78', end_color='1F4E78', fill_type='solid'),  # Azul oscuro
                'dia': PatternFill(start_color='FFC000', end_color='FFC000', fill_type='solid'),    # Amarillo/naranja
                'tarde': PatternFill(start_color='FF9900', end_color='FF9900', fill_type='solid'),  # Naranja
                'manana': PatternFill(start_color='92D050', end_color='92D050', fill_type='solid'),  # Verde claro
                'descanso': PatternFill(start_color='D9D9D9', end_color='D9D9D9', fill_type='solid'), # Gris claro
                'des': PatternFill(start_color='D9D9D9', end_color='D9D9D9', fill_type='solid'),     # Gris claro
            }
            
            # Función para obtener el color según la jornada del turno
            def obtener_color_por_turno(turno: str, turnos_info: dict) -> PatternFill:
                """Obtiene el color de relleno según la jornada del turno."""
                if not turno or pd.isna(turno):
                    return fill_white
                
                turno_str = str(turno).strip().upper()
                
                # Si es DES o descanso, usar color gris
                if turno_str == 'DES' or 'descanso' in turno_str.lower():
                    return colores_jornada.get('des', fill_white)
                
                # Mapear turno a jornada
                jornada_raw = turnos_info.get(turno_str, '')
                if not jornada_raw:
                    # Intentar con el turno original (sin convertir a mayúsculas)
                    turno_original = str(turno).strip()
                    jornada_raw = turnos_info.get(turno_original, '')
                
                if jornada_raw:
                    jornada_normalizada = normalizar_jornada(jornada_raw)
                    return colores_jornada.get(jornada_normalizada, fill_white)
                
                # Si no se encuentra mapeo, intentar normalizar el turno directamente
                jornada_normalizada = normalizar_jornada(turno_str)
                return colores_jornada.get(jornada_normalizada, fill_white)
            
            # Aplicar formato a cada hoja
            for sheet_name in workbook.sheetnames:
                ws = workbook[sheet_name]
                
                # Obtener el grupo correspondiente a esta hoja (puede necesitar normalización)
                grupo_hoja = sheet_name
                # Intentar cargar el mapeo de turnos para este grupo
                turnos_info = {}
                try:
                    # Intentar con el nombre de la hoja directamente
                    turnos_info = cargar_turnos_info(grupo_hoja)
                    # Si no funciona, intentar con variaciones comunes
                    if not turnos_info:
                        if grupo_hoja == 'Programacion':
                            turnos_info = cargar_turnos_info('Programación')
                        elif grupo_hoja.lower() == 'its':
                            turnos_info = cargar_turnos_info('ITS')
                except Exception as e:
                    print(f"Advertencia: No se pudo cargar turnos_info para grupo '{grupo_hoja}': {e}")
                
                # Obtener índices de columnas de información vs columnas de fechas
                columnas_info = ['Empleado', 'NombreEmpleado', 'Cargo']
                
                # Formatear encabezados (fila 1)
                for cell in ws[1]:
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.alignment = center_alignment
                    cell.border = border_style
                
                # Ajustar ancho de columnas y formatear celdas
                for col_idx, column in enumerate(ws.iter_cols(min_row=2, max_row=ws.max_row, min_col=1, max_col=ws.max_column), 1):
                    col_letter = get_column_letter(col_idx)
                    header_value = ws.cell(row=1, column=col_idx).value
                    
                    # Determinar ancho según el tipo de columna
                    if header_value in columnas_info:
                        # Columnas de información: ancho fijo
                        if header_value == 'Empleado':
                            ws.column_dimensions[col_letter].width = 12
                        elif header_value == 'NombreEmpleado':
                            ws.column_dimensions[col_letter].width = 30
                        elif header_value == 'Cargo':
                            ws.column_dimensions[col_letter].width = 25
                    else:
                        # Columnas de fechas: ancho más pequeño
                        ws.column_dimensions[col_letter].width = 11
                    
                    # Formatear celdas de datos
                    for row_idx, cell in enumerate(column, start=2):
                        # Aplicar bordes
                        cell.border = border_style
                        
                        # Aplicar alineación
                        if header_value in columnas_info:
                            cell.alignment = left_alignment
                        else:
                            cell.alignment = center_alignment
                        
                        # Aplicar colores según el tipo de columna
                        if header_value in columnas_info:
                            # Columnas de información: colores alternados (filas pares e impares)
                            if row_idx % 2 == 0:
                                cell.fill = fill_white
                            else:
                                cell.fill = fill_light
                        else:
                            # Columnas de fechas/turnos: color según jornada
                            turno_value = cell.value
                            color_jornada = obtener_color_por_turno(turno_value, turnos_info)
                            cell.fill = color_jornada
                            
                            # Aplicar fuente en negrita para mejor visibilidad
                            if turno_value and str(turno_value).strip().upper() != 'DES':
                                cell.font = Font(bold=True, size=10)
                            else:
                                cell.font = Font(size=10)
                
                # Congelar la primera fila (encabezados)
                ws.freeze_panes = 'A2'
            
            # Guardar el archivo con formato
            workbook.save(tmp_file_path)
            
            # Leer el archivo completo en memoria
            with open(tmp_file_path, 'rb') as f:
                excel_content = f.read()
            
            # Limpiar archivo temporal
            try:
                os.unlink(tmp_file_path)
            except Exception:
                pass
            
            # Crear respuesta HTTP con el contenido del archivo
            # Limpiar nombre del archivo: reemplazar espacios y caracteres problemáticos
            nombre_archivo_limpio = re.sub(r'[^\w\-_\.]', '_', nombre_malla)  # Solo letras, números, guiones y puntos
            nombre_archivo_limpio = re.sub(r'_+', '_', nombre_archivo_limpio)  # Reemplazar múltiples guiones bajos por uno
            nombre_archivo_limpio = nombre_archivo_limpio.strip('_')  # Eliminar guiones bajos al inicio y final
            # Asegurar que termine en .xlsx sin guiones bajos antes
            if nombre_archivo_limpio.endswith('_'):
                nombre_archivo_limpio = nombre_archivo_limpio[:-1]
            nombre_archivo = f"{nombre_archivo_limpio}.xlsx"
            
            response = HttpResponse(
                excel_content,
                content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
            )
            response['Content-Disposition'] = f'attachment; filename="{nombre_archivo}"'
            
            return response
        
        except Exception as e:
            # Limpiar archivo temporal en caso de error
            if tmp_file_path and os.path.exists(tmp_file_path):
                try:
                    os.unlink(tmp_file_path)
                except Exception:
                    pass
            raise
    
    except json.JSONDecodeError:
        return JsonResponse({'error': 'Error al decodificar JSON'}, status=400)
    except Exception as e:
        import traceback
        print(f'ERROR en guardar_malla_completa: {str(e)}')
        print(traceback.format_exc())
        return JsonResponse({
            'error': f'Error al generar Excel: {str(e)}',
            'traceback': traceback.format_exc()
        }, status=500)

def procesar_archivo_historico(request):
    """
    Procesa un archivo Excel de histórico y lo carga en la base de datos.
    Replica la funcionalidad del comando cargar_malla_historica pero desde la web.
    """
    if request.method != 'POST':
        return JsonResponse({'error': 'Método no permitido'}, status=405)
    
    try:
        # Obtener el archivo del request
        archivo_historico = request.FILES.get('archivo_historico')
        if not archivo_historico:
            return JsonResponse({'error': 'No se proporcionó archivo histórico'}, status=400)
        
        # Obtener parámetros opcionales
        grupo_especifico = request.POST.get('grupo', None)
        usuario = request.POST.get('usuario', request.user.username if hasattr(request, 'user') and request.user.is_authenticated else 'Usuario Web')
        hoja_especifica = request.POST.get('hoja', None)
        
        # Guardar archivo temporalmente
        with tempfile.NamedTemporaryFile(delete=False, suffix='.xlsx') as tmp_file:
            for chunk in archivo_historico.chunks():
                tmp_file.write(chunk)
            tmp_file_path = tmp_file.name
        
        try:
            # Leer todas las hojas del Excel
            excel_file = pd.ExcelFile(tmp_file_path)
            hojas = excel_file.sheet_names
            
            # Determinar qué hojas procesar
            if hoja_especifica:
                if hoja_especifica not in hojas:
                    return JsonResponse({'error': f'La hoja "{hoja_especifica}" no existe en el archivo'}, status=400)
                hojas_a_procesar = [hoja_especifica]
            elif grupo_especifico:
                # Buscar hoja que coincida con el grupo
                hojas_coincidentes = [h for h in hojas if grupo_especifico.lower() in h.lower() or h.lower() in grupo_especifico.lower()]
                if hojas_coincidentes:
                    hojas_a_procesar = hojas_coincidentes
                else:
                    hojas_a_procesar = hojas
            else:
                # Procesar todas las hojas
                hojas_a_procesar = hojas
            
            resultados = []
            mallas_creadas = 0
            
            # Procesar cada hoja
            for hoja in hojas_a_procesar:
                try:
                    df = pd.read_excel(tmp_file_path, sheet_name=hoja)
                    
                    # Usar el nombre de la hoja como grupo si no se especificó
                    grupo = grupo_especifico if grupo_especifico else hoja
                    
                    # Procesar la hoja
                    resultado_hoja = procesar_hoja_historica(df, grupo, usuario, tmp_file_path)
                    if resultado_hoja['success']:
                        mallas_creadas += 1
                    resultados.append(resultado_hoja)
                    
                except Exception as e:
                    resultados.append({
                        'hoja': hoja,
                        'success': False,
                        'error': str(e)
                    })
                    continue
            
            # Limpiar archivo temporal
            os.unlink(tmp_file_path)
            
            return JsonResponse({
                'success': True,
                'mensaje': f'Proceso completado: {mallas_creadas} malla(s) creada(s) de {len(hojas_a_procesar)} hoja(s) procesada(s)',
                'resultados': resultados,
                'mallas_creadas': mallas_creadas,
                'total_hojas': len(hojas_a_procesar)
            })
            
        except Exception as e:
            # Limpiar archivo temporal en caso de error
            if 'tmp_file_path' in locals() and os.path.exists(tmp_file_path):
                os.unlink(tmp_file_path)
            raise
            
    except Exception as e:
        import traceback
        print(f'ERROR en procesar_archivo_historico: {str(e)}')
        print(traceback.format_exc())
        return JsonResponse({
            'error': f'Error al procesar archivo histórico: {str(e)}',
            'traceback': traceback.format_exc()
        }, status=500)

def validar_y_corregir_datos_empleados(df):
    """
    Valida y corrige los datos de empleados del DataFrame usando la tabla Empleados
    como fuente de verdad. Corrige nombres en MAYÚSCULAS y cargos incorrectos.
    """
    from .models import Empleado
    
    correcciones = {
        'nombres_corregidos': 0,
        'cargos_corregidos': 0,
        'empleados_no_encontrados': [],
        'detalles': []
    }
    
    # Obtener todos los empleados de la BD en un diccionario para acceso rápido
    empleados_bd = {}
    for emp in Empleado.objects.all():
        empleados_bd[emp.cod_empleado] = {
            'nombre': emp.nombre_empleado,
            'cargo': emp.cargo
        }
    
    # Revisar cada fila del DataFrame
    for idx in df.index:
        empleado_id = int(df.at[idx, 'Empleado'])
        nombre_archivo = str(df.at[idx, 'NombreEmpleado']).strip()
        cargo_archivo = str(df.at[idx, 'Cargo']).strip()
        
        # Buscar empleado en la BD
        if empleado_id in empleados_bd:
            nombre_bd = empleados_bd[empleado_id]['nombre']
            cargo_bd = empleados_bd[empleado_id]['cargo']
            
            # Verificar y corregir nombre
            if nombre_archivo != nombre_bd:
                # Detectar si está en MAYÚSCULAS
                es_mayusculas = nombre_archivo == nombre_archivo.upper() and any(c.isalpha() for c in nombre_archivo)
                
                df.at[idx, 'NombreEmpleado'] = nombre_bd
                correcciones['nombres_corregidos'] += 1
                
                tipo_correccion = "MAYÚSCULAS" if es_mayusculas else "diferente"
                correcciones['detalles'].append(
                    f"[{empleado_id}] Nombre corregido ({tipo_correccion}): '{nombre_archivo}' → '{nombre_bd}'"
                )
            
            # Verificar y corregir cargo
            if cargo_archivo != cargo_bd:
                df.at[idx, 'Cargo'] = cargo_bd
                correcciones['cargos_corregidos'] += 1
                correcciones['detalles'].append(
                    f"[{empleado_id}] Cargo corregido: '{cargo_archivo}' → '{cargo_bd}'"
                )
        else:
            # Empleado no encontrado en la BD
            correcciones['empleados_no_encontrados'].append({
                'id': empleado_id,
                'nombre': nombre_archivo,
                'cargo': cargo_archivo
            })
    
    return df, correcciones

def procesar_hoja_historica(df, grupo, usuario, archivo_path):
    """
    Procesa una hoja del Excel y crea la malla histórica.
    Replica la lógica del comando cargar_malla_historica.
    Valida y corrige datos usando la tabla Empleados como referencia.
    """
    try:
        # Verificar columnas requeridas
        columnas_requeridas = ['Empleado', 'NombreEmpleado', 'Cargo']
        columnas_faltantes = [col for col in columnas_requeridas if col not in df.columns]
        if columnas_faltantes:
            return {
                'grupo': grupo,
                'success': False,
                'error': f'Columnas faltantes: {", ".join(columnas_faltantes)}'
            }
        
        # VALIDAR Y CORREGIR datos del DataFrame antes de procesar
        print(f"🔍 Validando datos de empleados para grupo '{grupo}'...")
        df, correcciones = validar_y_corregir_datos_empleados(df)
        
        # Reportar correcciones
        if correcciones['nombres_corregidos'] > 0 or correcciones['cargos_corregidos'] > 0:
            print(f"✅ Correcciones realizadas:")
            print(f"   - Nombres corregidos: {correcciones['nombres_corregidos']}")
            print(f"   - Cargos corregidos: {correcciones['cargos_corregidos']}")
            
            # Mostrar detalles (limitado a primeros 10)
            if correcciones['detalles']:
                print(f"   Detalles (primeros 10):")
                for detalle in correcciones['detalles'][:10]:
                    print(f"     {detalle}")
                if len(correcciones['detalles']) > 10:
                    print(f"     ... y {len(correcciones['detalles']) - 10} correcciones más")
        
        if correcciones['empleados_no_encontrados']:
            print(f"⚠️  Empleados no encontrados en la BD: {len(correcciones['empleados_no_encontrados'])}")
            for emp in correcciones['empleados_no_encontrados'][:5]:
                print(f"     - [{emp['id']}] {emp['nombre']} ({emp['cargo']})")
            if len(correcciones['empleados_no_encontrados']) > 5:
                print(f"     ... y {len(correcciones['empleados_no_encontrados']) - 5} más")
        
        # Obtener columnas de fechas (todas excepto las fijas y Estado si existe)
        columnas_fijas = ['Empleado', 'NombreEmpleado', 'Cargo']
        if 'Estado' in df.columns:
            columnas_fijas.append('Estado')
        
        columnas_fechas = [col for col in df.columns if col not in columnas_fijas]
        
        # Convertir fechas a formato datetime
        fechas_parseadas = []
        for col in columnas_fechas:
            try:
                fecha = pd.to_datetime(col, format='%d/%m/%Y')
                fechas_parseadas.append((col, fecha))
            except Exception:
                try:
                    fecha = pd.to_datetime(col)
                    fechas_parseadas.append((col, fecha))
                except Exception:
                    continue
        
        if not fechas_parseadas:
            return {
                'grupo': grupo,
                'success': False,
                'error': 'No se encontraron columnas de fechas válidas'
            }
        
        fecha_inicio = min(f[1] for f in fechas_parseadas).date()
        fecha_fin = max(f[1] for f in fechas_parseadas).date()
        
        # Contar empleados activos
        if 'Estado' in df.columns:
            empleados_activos = df[df['Estado'].astype(str).str.strip().str.upper() == 'ACTIVO'].shape[0]
        else:
            empleados_activos = 0
        
        # Nombre fijo por grupo
        nombre = f'Malla {grupo}'
        
        # Buscar malla activa existente para este grupo
        malla_existente = MallaTurnosHistorica.objects.filter(
            grupo=grupo,
            activa=True
        ).first()
        
        if malla_existente:
            # CONCATENAR con malla existente SIN ELIMINAR datos históricos
            fecha_inicio_combinada = min(malla_existente.fecha_inicio, fecha_inicio)
            fecha_fin_combinada = max(malla_existente.fecha_fin, fecha_fin)
            
            # Detectar solapamiento para informar al usuario
            hay_solapamiento = not (fecha_fin < malla_existente.fecha_inicio or fecha_inicio > malla_existente.fecha_fin)
            
            # YA NO eliminamos asignaciones solapadas, se preserva la historia
            # Los duplicados serán manejados con ignore_conflicts=True en bulk_create
            cantidad_eliminadas = 0
            
            # Actualizar campos de la malla con el rango combinado
            malla_existente.fecha_inicio = fecha_inicio_combinada
            malla_existente.fecha_fin = fecha_fin_combinada
            malla_existente.total_empleados = max(malla_existente.total_empleados, len(df))
            malla_existente.total_empleados_activos = max(malla_existente.total_empleados_activos, empleados_activos)
            if usuario:
                malla_existente.usuario_creador = usuario
            malla_existente.save()
            
            malla = malla_existente
            if hay_solapamiento:
                accion = 'actualizada (con solapamiento - datos previos preservados)'
            else:
                accion = 'actualizada'
        else:
            # CREAR nueva malla
            malla = MallaTurnosHistorica.objects.create(
                nombre=nombre,
                fecha_inicio=fecha_inicio,
                fecha_fin=fecha_fin,
                grupo=grupo,
                total_empleados=len(df),
                total_empleados_activos=empleados_activos,
                usuario_creador=usuario,
                activa=True,
                archivo_original=None
            )
            accion = 'creada'
            cantidad_eliminadas = 0
        
        # Transformar columnas de fechas a filas (melt/unpivot)
        asignaciones = []
        contador = 0
        
        for idx, row in df.iterrows():
            empleado_id = int(row['Empleado'])
            nombre_empleado = str(row['NombreEmpleado'])
            cargo = str(row['Cargo'])
            
            for col_fecha, fecha_dt in fechas_parseadas:
                turno = str(row[col_fecha]) if pd.notna(row[col_fecha]) else 'DES'
                
                asignaciones.append(
                    AsignacionTurnoHistorica(
                        malla=malla,
                        empleado_id=empleado_id,
                        nombre_empleado=nombre_empleado,
                        cargo=cargo,
                        fecha=fecha_dt.date(),
                        turno=turno
                    )
                )
                contador += 1
                
                # Insertar en lotes para mejor rendimiento
                # Usar update_conflicts para actualizar registros existentes en lugar de ignorarlos
                if len(asignaciones) >= 1000:
                    AsignacionTurnoHistorica.objects.bulk_create(
                        asignaciones, 
                        update_conflicts=True,
                        update_fields=['nombre_empleado', 'cargo', 'turno'],
                        unique_fields=['malla', 'empleado_id', 'fecha']
                    )
                    asignaciones = []
        
        # Insertar las restantes
        if asignaciones:
            AsignacionTurnoHistorica.objects.bulk_create(
                asignaciones, 
                update_conflicts=True,
                update_fields=['nombre_empleado', 'cargo', 'turno'],
                unique_fields=['malla', 'empleado_id', 'fecha']
            )
        
        # Contar asignaciones totales en la malla después de la inserción
        total_asignaciones_malla = AsignacionTurnoHistorica.objects.filter(malla=malla).count()
        
        return {
            'grupo': grupo,
            'success': True,
            'accion': accion,
            'malla_nombre': malla.nombre,
            'fecha_inicio': str(malla.fecha_inicio),
            'fecha_fin': str(malla.fecha_fin),
            'asignaciones_procesadas': contador,
            'asignaciones_eliminadas': cantidad_eliminadas,
            'total_asignaciones_malla': total_asignaciones_malla,
            'total_empleados': malla.total_empleados,
            'empleados_activos': malla.total_empleados_activos,
            'dias_procesados': len(fechas_parseadas),
            'correcciones': {
                'nombres': correcciones['nombres_corregidos'],
                'cargos': correcciones['cargos_corregidos'],
                'empleados_no_encontrados': len(correcciones['empleados_no_encontrados'])
            },
            'nota': 'Datos validados y corregidos automáticamente desde la tabla Empleados'
        }
        
    except Exception as e:
        import traceback
        return {
            'grupo': grupo,
            'success': False,
            'error': str(e),
            'traceback': traceback.format_exc()
        }


# ========== VISTAS PARA ENVÍO DE TURNOS POR EMAIL ==========

from .email_utils import enviar_turno_email

def vista_envio_turnos(request):
    """Vista principal para envío de turnos"""
    return render(request, 'asignador_turnos/envio_turnos.html')


def obtener_empleados_para_envio(request):
    """Obtiene lista de empleados con turnos en el período especificado"""
    if request.method != 'POST':
        return JsonResponse({'error': 'Método no permitido'}, status=405)
    
    try:
        data = json.loads(request.body)
        grupo = data.get('grupo')
        cargo = data.get('cargo', None)
        empleado_id = data.get('empleado_id', None)
        fecha_inicio = datetime.strptime(data['fecha_inicio'], '%Y-%m-%d').date()
        fecha_fin = datetime.strptime(data['fecha_fin'], '%Y-%m-%d').date()
        
        # Buscar empleados con asignaciones en el período
        query = AsignacionTurnoHistorica.objects.filter(
            fecha__gte=fecha_inicio,
            fecha__lte=fecha_fin
        )
        
        if grupo:
            # Filtrar por grupo a través de join con Empleados
            empleados_grupo = Empleado.objects.filter(grupo=grupo).values_list('cod_empleado', flat=True)
            query = query.filter(empleado_id__in=empleados_grupo)
        
        if cargo:
            query = query.filter(cargo=cargo)
        
        if empleado_id:
            # Filtrar por empleado específico
            query = query.filter(empleado_id=int(empleado_id))
        
        # Obtener IDs únicos de empleados
        empleados_ids = query.values_list('empleado_id', flat=True).distinct()
        
        # Obtener detalles de empleados
        empleados = Empleado.objects.filter(cod_empleado__in=empleados_ids)
        
        empleados_list = []
        for emp in empleados:
            # Contar días con turnos
            total_dias = AsignacionTurnoHistorica.objects.filter(
                empleado_id=emp.cod_empleado,
                fecha__gte=fecha_inicio,
                fecha__lte=fecha_fin
            ).count()
            
            empleados_list.append({
                'id': emp.cod_empleado,
                'nombre': emp.nombre_empleado,
                'cargo': emp.cargo,
                'grupo': emp.grupo,
                'email': emp.email_empresa or 'Sin email',
                'tiene_email': bool(emp.email_empresa),
                'total_dias': total_dias
            })
        
        return JsonResponse({
            'success': True,
            'empleados': empleados_list,
            'total': len(empleados_list)
        })
        
    except Exception as e:
        import traceback
        print(f'ERROR en obtener_empleados_para_envio: {str(e)}')
        print(traceback.format_exc())
        return JsonResponse({'error': str(e)}, status=500)


def enviar_turnos_masivo(request):
    """Envía turnos a múltiples empleados"""
    if request.method != 'POST':
        return JsonResponse({'error': 'Método no permitido'}, status=405)
    
    try:
        data = json.loads(request.body)
        empleados_ids = data.get('empleados_ids', [])
        grupo = data.get('grupo')
        cargo = data.get('cargo', '')
        fecha_inicio = datetime.strptime(data['fecha_inicio'], '%Y-%m-%d').date()
        fecha_fin = datetime.strptime(data['fecha_fin'], '%Y-%m-%d').date()
        usuario = data.get('usuario', 'Usuario Web')
        
        resultados = []
        enviados = 0
        fallidos = 0
        
        for empleado_id in empleados_ids:
            resultado = enviar_turno_email(
                empleado_id=empleado_id,
                grupo=grupo,
                cargo=cargo,
                fecha_inicio=fecha_inicio,
                fecha_fin=fecha_fin,
                usuario_solicitante=usuario
            )
            
            resultados.append({
                'empleado_id': empleado_id,
                **resultado
            })
            
            if resultado['success']:
                enviados += 1
            else:
                fallidos += 1
        
        return JsonResponse({
            'success': True,
            'total_procesados': len(empleados_ids),
            'enviados': enviados,
            'fallidos': fallidos,
            'resultados': resultados
        })
        
    except Exception as e:
        import traceback
        print(f'ERROR en enviar_turnos_masivo: {str(e)}')
        print(traceback.format_exc())
        return JsonResponse({'error': str(e)}, status=500)


def historial_envios(request):
    """Obtiene historial de envíos realizados"""
    try:
        from .models import EnvioTurno
        
        dias = int(request.GET.get('dias', 30))
        fecha_limite = datetime.now() - timedelta(days=dias)
        
        envios = EnvioTurno.objects.filter(
            fecha_envio__gte=fecha_limite
        ).order_by('-fecha_envio')[:100]
        
        envios_list = [{
            'id': e.id,
            'empleado_id': e.empleado_id,
            'nombre_empleado': e.nombre_empleado,
            'email': e.email,
            'grupo': e.grupo,
            'cargo': e.cargo,
            'fecha_inicio': e.fecha_inicio.strftime('%Y-%m-%d'),
            'fecha_fin': e.fecha_fin.strftime('%Y-%m-%d'),
            'fecha_envio': e.fecha_envio.strftime('%Y-%m-%d %H:%M:%S'),
            'estado': e.estado,
            'error_mensaje': e.error_mensaje,
            'usuario_solicitante': e.usuario_solicitante,
            'total_dias': e.total_dias_enviados
        } for e in envios]
        
        return JsonResponse({
            'success': True,
            'envios': envios_list
        })
        
    except Exception as e:
        import traceback
        print(f'ERROR en historial_envios: {str(e)}')
        print(traceback.format_exc())
        return JsonResponse({'error': str(e)}, status=500)