"""
Comando de Django para cargar mallas históricas desde archivos Excel.
Transforma las columnas de fechas en filas de asignaciones.
"""
from django.core.management.base import BaseCommand
from asignador_turnos.models import MallaTurnosHistorica, AsignacionTurnoHistorica
import pandas as pd
import os


class Command(BaseCommand):
    help = 'Carga mallas históricas desde archivos Excel. Transforma columnas de fechas en filas.'

    def add_arguments(self, parser):
        parser.add_argument('archivo', type=str, help='Ruta al archivo Excel')
        parser.add_argument('--grupo', type=str, 
                          help='Grupo de trabajo específico (opcional, si no se proporciona procesa todas las hojas)')
        parser.add_argument('--nombre', type=str, 
                          help='Nombre base de la malla (opcional, se genera automáticamente si no se proporciona)')
        parser.add_argument('--usuario', type=str, 
                          help='Usuario que está cargando la malla')
        parser.add_argument('--hoja', type=str,
                          help='Nombre de la hoja específica a procesar (opcional, si no se proporciona procesa todas)')

    def procesar_hoja(self, df, grupo, nombre_base, usuario, archivo_path):
        """Procesa una hoja del Excel y crea la malla histórica"""

        # Verificar columnas requeridas
        columnas_requeridas = ['Empleado', 'NombreEmpleado', 'Cargo']
        columnas_faltantes = [col for col in columnas_requeridas if col not in df.columns]
        if columnas_faltantes:
            self.stdout.write(self.style.ERROR(
                f'❌ Columnas faltantes en la hoja "{grupo}": {", ".join(columnas_faltantes)}'
            ))
            return False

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
                    # Intentar otro formato común
                    fecha = pd.to_datetime(col)
                    fechas_parseadas.append((col, fecha))
                except Exception:
                    self.stdout.write(self.style.WARNING(
                        f'⚠️  No se pudo parsear fecha: {col}'
                    ))

        if not fechas_parseadas:
            self.stdout.write(self.style.ERROR(f'❌ No se encontraron columnas de fechas válidas en la hoja "{grupo}"'))
            return False

        fecha_inicio = min(f[1] for f in fechas_parseadas).date()
        fecha_fin = max(f[1] for f in fechas_parseadas).date()

        # Contar empleados activos
        if 'Estado' in df.columns:
            empleados_activos = df[df['Estado'].astype(str).str.strip().str.upper() == 'ACTIVO'].shape[0]
        else:
            empleados_activos = 0
            self.stdout.write(self.style.WARNING(
                f'⚠️  No se encontró columna "Estado" en la hoja "{grupo}", se asumirá 0 empleados activos'
            ))

        # Nombre fijo por grupo
        nombre = f'Malla {grupo}'

        # Buscar malla activa existente para este grupo
        malla_existente = MallaTurnosHistorica.objects.filter(
            grupo=grupo,
            activa=True
        ).first()
        
        if malla_existente:
            # CONCATENAR con malla existente
            self.stdout.write(f'\n🔄 Concatenando con malla existente para grupo "{grupo}"')
            self.stdout.write(f'   📅 Período existente: {malla_existente.fecha_inicio} - {malla_existente.fecha_fin}')
            self.stdout.write(f'   📅 Período nuevo: {fecha_inicio} - {fecha_fin}')
            
            # Calcular el rango combinado (mínimo y máximo de ambos períodos)
            fecha_inicio_combinada = min(malla_existente.fecha_inicio, fecha_inicio)
            fecha_fin_combinada = max(malla_existente.fecha_fin, fecha_fin)
            
            # Detectar solapamiento
            hay_solapamiento = not (fecha_fin < malla_existente.fecha_inicio or fecha_inicio > malla_existente.fecha_fin)
            
            if hay_solapamiento:
                self.stdout.write(self.style.WARNING(
                    f'   ⚠️  Detectado solapamiento de fechas. Se eliminarán asignaciones del período solapado.'
                ))
                # Eliminar solo las asignaciones que se solapan con el nuevo período
                cantidad_eliminadas = AsignacionTurnoHistorica.objects.filter(
                    malla=malla_existente,
                    fecha__gte=fecha_inicio,
                    fecha__lte=fecha_fin
                ).delete()[0]
                self.stdout.write(f'   🗑️  Eliminadas {cantidad_eliminadas} asignaciones del período solapado')
            else:
                self.stdout.write(self.style.SUCCESS(
                    f'   ✅ No hay solapamiento. Se concatenarán ambos períodos.'
                ))
            
            # Actualizar campos de la malla con el rango combinado
            malla_existente.fecha_inicio = fecha_inicio_combinada
            malla_existente.fecha_fin = fecha_fin_combinada
            # Actualizar total de empleados (usar el máximo entre el existente y el nuevo)
            malla_existente.total_empleados = max(malla_existente.total_empleados, len(df))
            # Actualizar empleados activos (usar el máximo)
            malla_existente.total_empleados_activos = max(malla_existente.total_empleados_activos, empleados_activos)
            if usuario:
                malla_existente.usuario_creador = usuario
            malla_existente.save()
            
            malla = malla_existente
            self.stdout.write(f'   📅 Período combinado: {fecha_inicio_combinada} - {fecha_fin_combinada}')
            
        else:
            # CREAR nueva malla
            self.stdout.write(f'\n📝 Creando nueva malla para grupo "{grupo}"')
            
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

        self.stdout.write(self.style.SUCCESS(
            f'✅ Malla: {malla.nombre}'
        ))
        self.stdout.write(f'   📅 Período: {malla.fecha_inicio} - {malla.fecha_fin}')
        self.stdout.write(f'   👥 Total empleados: {malla.total_empleados}')
        self.stdout.write(f'   ✅ Empleados activos: {malla.total_empleados_activos}')

        # Transformar columnas de fechas a filas (melt/unpivot)
        self.stdout.write(f'🔄 Transformando {len(fechas_parseadas)} días × {len(df)} empleados = {len(fechas_parseadas) * len(df)} asignaciones...')
        
        asignaciones = []
        total = len(df) * len(fechas_parseadas)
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
                if len(asignaciones) >= 1000:
                    AsignacionTurnoHistorica.objects.bulk_create(asignaciones, ignore_conflicts=True)
                    self.stdout.write(f'   ⏳ Procesadas {contador}/{total} asignaciones... ({contador*100//total}%)')
                    asignaciones = []

        # Insertar las restantes
        if asignaciones:
            AsignacionTurnoHistorica.objects.bulk_create(asignaciones, ignore_conflicts=True)

        # Contar asignaciones totales en la malla después de la inserción
        total_asignaciones_malla = AsignacionTurnoHistorica.objects.filter(malla=malla).count()
        
        self.stdout.write(self.style.SUCCESS(
            f'✅ Grupo "{grupo}" cargado exitosamente!'
        ))
        self.stdout.write(f'   📊 Asignaciones nuevas agregadas: {contador}')
        self.stdout.write(f'   📊 Total asignaciones en malla: {total_asignaciones_malla}')
        self.stdout.write(f'   👥 Empleados: {malla.total_empleados}')
        self.stdout.write(f'   ✅ Empleados activos: {malla.total_empleados_activos}')
        self.stdout.write(f'   📅 Días nuevos: {len(fechas_parseadas)}')
        
        return True

    def handle(self, *args, **options):
        archivo = options['archivo']
        grupo_especifico = options.get('grupo')
        nombre_base = options.get('nombre')
        usuario = options.get('usuario')
        hoja_especifica = options.get('hoja')

        if not os.path.exists(archivo):
            self.stdout.write(self.style.ERROR(f'❌ Archivo no encontrado: {archivo}'))
            return

        # Leer todas las hojas del Excel
        self.stdout.write(f'📖 Leyendo archivo: {archivo}')
        try:
            excel_file = pd.ExcelFile(archivo)
            hojas = excel_file.sheet_names
            self.stdout.write(f'📋 Hojas encontradas: {", ".join(hojas)}')
        except Exception as e:
            self.stdout.write(self.style.ERROR(f'❌ Error al leer el archivo: {str(e)}'))
            return

        # Determinar qué hojas procesar
        if hoja_especifica:
            if hoja_especifica not in hojas:
                self.stdout.write(self.style.ERROR(f'❌ La hoja "{hoja_especifica}" no existe en el archivo'))
                return
            hojas_a_procesar = [hoja_especifica]
        elif grupo_especifico:
            # Buscar hoja que coincida con el grupo
            hojas_coincidentes = [h for h in hojas if grupo_especifico.lower() in h.lower() or h.lower() in grupo_especifico.lower()]
            if hojas_coincidentes:
                hojas_a_procesar = hojas_coincidentes
            else:
                self.stdout.write(self.style.WARNING(
                    f'⚠️  No se encontró hoja que coincida con "{grupo_especifico}". Procesando todas las hojas.'
                ))
                hojas_a_procesar = hojas
        else:
            # Procesar todas las hojas
            hojas_a_procesar = hojas

        # Procesar cada hoja
        mallas_creadas = 0
        for hoja in hojas_a_procesar:
            self.stdout.write(f'\n{"="*60}')
            self.stdout.write(f'📄 Procesando hoja: {hoja}')
            self.stdout.write(f'{"="*60}')
            
            try:
                df = pd.read_excel(archivo, sheet_name=hoja)
                
                # Usar el nombre de la hoja como grupo si no se especificó
                grupo = grupo_especifico if grupo_especifico else hoja
                
                if self.procesar_hoja(df, grupo, nombre_base, usuario, archivo):
                    mallas_creadas += 1
            except Exception as e:
                self.stdout.write(self.style.ERROR(
                    f'❌ Error al procesar la hoja "{hoja}": {str(e)}'
                ))
                continue

        # Resumen final
        self.stdout.write(f'\n{"="*60}')
        self.stdout.write(self.style.SUCCESS(
            f'✅ Proceso completado: {mallas_creadas} malla(s) creada(s) de {len(hojas_a_procesar)} hoja(s) procesada(s)'
        ))
        self.stdout.write(f'{"="*60}')

