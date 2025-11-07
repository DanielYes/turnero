from django.shortcuts import render
from django.http import JsonResponse
from sqlalchemy import create_engine
import os
import pandas as pd
from dotenv import load_dotenv
import json

load_dotenv()

def obtener_datos_iniciales():
    """Función helper para cargar datos iniciales del formulario"""
    sql_key = os.getenv('SQL_KEY')
    url = f'postgresql://daniel.cardenas:{sql_key}@10.0.22.11:5432/GRMDW'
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
    
    # Crear la lista de cargos para el query (con comillas simples)
    cargos_str = ', '.join([f"'{cargo}'" for cargo in todos_los_cargos])
    
    # Consultar la base de datos para obtener el conteo de personal por cargo
    query_personal = f'''
    SELECT 
        "Cargo",
        COUNT(*) as "CantidadPersonal"
    FROM public."DimEmpleados"
    WHERE "EstadoEmpleado" = 'A'
        AND "Cargo" IN ({cargos_str})
    GROUP BY "Cargo";
    '''
    
    df_personal = pd.read_sql_query(query_personal, con=engine)
    
    # Crear diccionario con el conteo de personal por cargo
    conteo_personal = dict(zip(df_personal['Cargo'], df_personal['CantidadPersonal']))
    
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
    context = {
        'dias_festivos': datos['dias_festivos'],
        'tabla_grupos': datos['tabla_grupos'],
        'total_especialidades': datos['total_especialidades'],
        'total_personal': datos['total_personal'],
        'mostrar_formulario': True
    }
    return render(request, 'asignador_turnos/index.html', context)

def procesar_distribucion(request):
    """Procesa el formulario y muestra la distribución de personal"""
    # Obtener datos del formulario
    grupos_seleccionados = request.POST.getlist('grupos')
    fecha_inicio = request.POST.get('fecha_inicio')
    fecha_fin = request.POST.get('fecha_fin')
    incluir_vacaciones = 'incluir_vacaciones' in request.POST
    incluir_incapacidades = 'incluir_incapacidades' in request.POST
    incluir_restricciones = 'incluir_restricciones' in request.POST
    
    # Conectar a la base de datos
    sql_key = os.getenv('SQL_KEY')
    url = f'postgresql://daniel.cardenas:{sql_key}@10.0.22.11:5432/GRMDW'
    engine = create_engine(url, connect_args={'client_encoding': 'utf8'})
    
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
            
            # Consultar cantidad de personal de esta especialidad
            query_personal_especialidad = f'''
            SELECT COUNT(*) as total
            FROM public."DimEmpleados"
            WHERE "EstadoEmpleado" = 'A'
                AND "Cargo" = '{nombre_especialidad}';
            '''
            
            df_personal = pd.read_sql_query(query_personal_especialidad, con=engine)
            total_personal = int(df_personal['total'].iloc[0]) if not df_personal.empty else 0
            
            especialidades_del_grupo.append({
                'nombre': nombre_especialidad,
                'total_personal': total_personal,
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
    
    # Preparar contexto para el template
    context = {
        'mostrar_resultados': True,
        'grupos_seleccionados': grupos_a_procesar,
        'fecha_inicio': fecha_inicio,
        'fecha_fin': fecha_fin,
        'incluir_vacaciones': incluir_vacaciones,
        'incluir_incapacidades': incluir_incapacidades,
        'incluir_restricciones': incluir_restricciones,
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