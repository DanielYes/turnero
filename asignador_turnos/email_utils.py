from datetime import datetime, timedelta
from django.core.mail import EmailMessage
from django.conf import settings
from .models import Empleado, AsignacionTurnoHistorica, EnvioTurno
from .generar_mallla_utils import cargar_horarios_turnos
from io import BytesIO
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side


def obtener_turnos_empleado(empleado_id, grupo, cargo, fecha_inicio, fecha_fin):
    """Obtiene turnos de un empleado en el rango de fechas"""
    turnos = AsignacionTurnoHistorica.objects.filter(
        empleado_id=empleado_id,
        fecha__gte=fecha_inicio,
        fecha__lte=fecha_fin
    ).order_by('fecha')
    return list(turnos)


def calcular_duracion_turno(hora_inicio, hora_fin):
    """Calcula duración en horas entre dos times"""
    if not hora_inicio or not hora_fin:
        return 0
    
    inicio_dt = datetime.combine(datetime.today(), hora_inicio)
    fin_dt = datetime.combine(datetime.today(), hora_fin)
    
    # Manejar turnos que cruzan medianoche
    if fin_dt < inicio_dt:
        fin_dt += timedelta(days=1)
    
    diferencia = fin_dt - inicio_dt
    return diferencia.total_seconds() / 3600


def generar_html_email(empleado, turnos_data, horarios_turnos, fecha_inicio, fecha_fin):
    """Genera HTML del email según formato greenmóvil"""
    import logging
    logger = logging.getLogger(__name__)
    
    # Obtener mes del período
    meses = {
        1: 'Enero', 2: 'Febrero', 3: 'Marzo', 4: 'Abril',
        5: 'Mayo', 6: 'Junio', 7: 'Julio', 8: 'Agosto',
        9: 'Septiembre', 10: 'Octubre', 11: 'Noviembre', 12: 'Diciembre'
    }
    mes_nombre = f"{meses[fecha_inicio.month]} {fecha_inicio.year}"
    
    # Debug: ver horarios cargados
    logger.info(f"[EMAIL] Horarios cargados: {len(horarios_turnos)} turnos")
    logger.info(f"[EMAIL] Turnos disponibles: {list(horarios_turnos.keys())}")
    
    # Generar filas de la tabla
    filas_html = ""
    for turno_data in turnos_data:
        fecha = turno_data['fecha']
        turno = turno_data['turno']
        
        # Obtener horarios del turno
        hora_inicio = ""
        hora_fin = ""
        duracion = ""
        
        if turno != 'DES' and turno in horarios_turnos:
            inicio_time = horarios_turnos[turno].get('inicio')
            fin_time = horarios_turnos[turno].get('fin')
            
            if inicio_time:
                hora_inicio = inicio_time.strftime('%H:%M')
            if fin_time:
                hora_fin = fin_time.strftime('%H:%M')
            if inicio_time and fin_time:
                duracion = f"{calcular_duracion_turno(inicio_time, fin_time):.1f}"
        elif turno != 'DES':
            logger.warning(f"[EMAIL] Turno '{turno}' no encontrado en horarios_turnos")
        
        filas_html += f"""
        <tr>
            <td style="border: 1px solid #ccc; padding: 10px; text-align: center;">{fecha.strftime('%Y-%m-%d')}</td>
            <td style="border: 1px solid #ccc; padding: 10px; text-align: center; font-weight: bold; color: #7CB342;">{turno}</td>
            <td style="border: 1px solid #ccc; padding: 10px; text-align: center;">{hora_inicio}</td>
            <td style="border: 1px solid #ccc; padding: 10px; text-align: center;">{hora_fin}</td>
            <td style="border: 1px solid #ccc; padding: 10px; text-align: center;">{duracion}</td>
            <td style="border: 1px solid #ccc; padding: 10px;"></td>
        </tr>"""
    
    # HTML completo
    html = f"""
    <!DOCTYPE html>
    <html>
    <head>
        <meta charset="UTF-8">
        <style>
            body {{ font-family: Arial, sans-serif; margin: 0; padding: 20px; background-color: #f5f5f5; }}
            .container {{ max-width: 800px; margin: 0 auto; background-color: white; }}
            .header {{ background-color: #8BC34A; padding: 25px 30px; }}
            .header h1 {{ margin: 0; font-size: 36px; }}
            .header .green {{ color: #4CAF50; }}
            .header .black {{ color: #333; }}
            .content {{ padding: 30px; }}
            .info-box {{ border: 2px solid #333; padding: 20px 25px; margin: 20px 0; background-color: #fafafa; }}
            .info-row {{ display: block; margin-bottom: 10px; }}
            .info-row:last-child {{ margin-bottom: 0; }}
            .info-label {{ font-weight: bold; color: #333; display: inline; }}
            .info-value {{ color: #555; display: inline; margin-left: 5px; }}
            table {{ width: 100%; border-collapse: collapse; margin-top: 20px; }}
            th {{ background-color: #7CB342; color: white; padding: 12px 10px; border: 1px solid #ccc; text-align: left; font-weight: bold; }}
            td {{ padding: 10px; border: 1px solid #ccc; }}
            .section-title {{ background-color: #E3F2FD; padding: 12px 15px; margin-top: 25px; margin-bottom: 10px; font-size: 16px; font-weight: bold; color: #1976D2; }}
        </style>
    </head>
    <body>
        <div class="container">
            <div class="header">
                <h1><span class="green">green</span><span class="black">móvil</span></h1>
            </div>
            
            <div class="content">
                <div class="info-box">
                    <div class="info-row">
                        <span class="info-label">ID:</span>
                        <span class="info-value">{empleado.cod_empleado}</span>
                    </div>
                    <div class="info-row">
                        <span class="info-label">Nombre:</span>
                        <span class="info-value">{empleado.nombre_empleado}</span>
                    </div>
                    <div class="info-row">
                        <span class="info-label">Área:</span>
                        <span class="info-value">{empleado.grupo}</span>
                    </div>
                    <div class="info-row">
                        <span class="info-label">Mes:</span>
                        <span class="info-value">{mes_nombre}</span>
                    </div>
                    <div class="info-row">
                        <span class="info-label">Fecha de emisión:</span>
                        <span class="info-value">{datetime.now().strftime('%Y-%m-%d')}</span>
                    </div>
                    <div class="info-row">
                        <span class="info-label">Responsable:</span>
                        <span class="info-value">Sistema de Turnos</span>
                    </div>
                </div>
                
                <div class="section-title">Programación de Turnos</div>
                
                <table>
                    <thead>
                        <tr>
                            <th>Fecha</th>
                            <th>Turno</th>
                            <th>Hora Inicio</th>
                            <th>Hora Fin</th>
                            <th>Duración (h)</th>
                            <th>Observaciones</th>
                        </tr>
                    </thead>
                    <tbody>
                        {filas_html}
                    </tbody>
                </table>
            </div>
        </div>
    </body>
    </html>
    """
    return html


def generar_excel_adjunto(empleado, turnos_data, horarios_turnos, fecha_inicio, fecha_fin):
    """Genera Excel con el mismo formato"""
    import logging
    logger = logging.getLogger(__name__)
    
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Turnos"
    
    # Estilos
    header_fill = PatternFill(start_color="7CB342", end_color="7CB342", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    border_style = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    # Obtener mes del período
    meses = {
        1: 'Enero', 2: 'Febrero', 3: 'Marzo', 4: 'Abril',
        5: 'Mayo', 6: 'Junio', 7: 'Julio', 8: 'Agosto',
        9: 'Septiembre', 10: 'Octubre', 11: 'Noviembre', 12: 'Diciembre'
    }
    mes_nombre = f"{meses[fecha_inicio.month]} {fecha_inicio.year}"
    
    logger.info(f"[EXCEL] Generando Excel con {len(horarios_turnos)} horarios")
    
    # Estilo para etiquetas
    label_font = Font(bold=True, size=11)
    value_font = Font(size=11)
    
    # Info del empleado (primeras filas)
    ws['A1'] = 'ID:'
    ws['A1'].font = label_font
    ws['B1'] = empleado.cod_empleado
    ws['B1'].font = value_font
    ws['D1'] = 'Área:'
    ws['D1'].font = label_font
    ws['E1'] = empleado.grupo
    ws['E1'].font = value_font
    
    ws['A2'] = 'Nombre:'
    ws['A2'].font = label_font
    ws['B2'] = empleado.nombre_empleado
    ws['B2'].font = value_font
    
    ws['A3'] = 'Mes:'
    ws['A3'].font = label_font
    ws['B3'] = mes_nombre
    ws['B3'].font = value_font
    ws['D3'] = 'Fecha de emisión:'
    ws['D3'].font = label_font
    ws['E3'] = datetime.now().strftime('%Y-%m-%d')
    ws['E3'].font = value_font
    
    ws['D4'] = 'Responsable:'
    ws['D4'].font = label_font
    ws['E4'] = 'Sistema de Turnos'
    ws['E4'].font = value_font
    
    # Ajustar altura de filas de info
    ws.row_dimensions[1].height = 20
    ws.row_dimensions[2].height = 20
    ws.row_dimensions[3].height = 20
    ws.row_dimensions[4].height = 20
    
    # Título de programación
    ws['A6'] = 'Programación de Turnos'
    ws['A6'].font = Font(bold=True, size=12, color="1976D2")
    ws['A6'].fill = PatternFill(start_color="E3F2FD", end_color="E3F2FD", fill_type="solid")
    ws['A6'].alignment = Alignment(vertical='center')
    ws.row_dimensions[6].height = 25
    
    # Tabla de turnos
    row = 7
    headers = ['Fecha', 'Turno', 'Hora Inicio', 'Hora Fin', 'Duración (h)', 'Observaciones']
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=row, column=col, value=header)
        cell.fill = header_fill
        cell.font = header_font
        cell.border = border_style
        cell.alignment = Alignment(horizontal='center', vertical='center')
    
    ws.row_dimensions[row].height = 25
    
    # Datos
    turno_fill = PatternFill(start_color="E8F5E9", end_color="E8F5E9", fill_type="solid")
    turno_font = Font(bold=True, color="7CB342", size=11)
    
    for turno_data in turnos_data:
        row += 1
        
        # Fecha
        cell = ws.cell(row=row, column=1, value=turno_data['fecha'].strftime('%Y-%m-%d'))
        cell.border = border_style
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.font = value_font
        
        # Turno
        cell = ws.cell(row=row, column=2, value=turno_data['turno'])
        cell.border = border_style
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.font = turno_font
        cell.fill = turno_fill
        
        turno = turno_data['turno']
        if turno != 'DES' and turno in horarios_turnos:
            inicio = horarios_turnos[turno].get('inicio')
            fin = horarios_turnos[turno].get('fin')
            
            # Hora Inicio
            if inicio:
                cell = ws.cell(row=row, column=3, value=inicio.strftime('%H:%M'))
                cell.border = border_style
                cell.alignment = Alignment(horizontal='center', vertical='center')
                cell.font = value_font
            
            # Hora Fin
            if fin:
                cell = ws.cell(row=row, column=4, value=fin.strftime('%H:%M'))
                cell.border = border_style
                cell.alignment = Alignment(horizontal='center', vertical='center')
                cell.font = value_font
            
            # Duración
            if inicio and fin:
                duracion = calcular_duracion_turno(inicio, fin)
                cell = ws.cell(row=row, column=5, value=f"{duracion:.1f}")
                cell.border = border_style
                cell.alignment = Alignment(horizontal='center', vertical='center')
                cell.font = value_font
        elif turno != 'DES':
            logger.warning(f"[EXCEL] Turno '{turno}' no encontrado en horarios")
        
        # Observaciones
        cell = ws.cell(row=row, column=6, value="")
        cell.border = border_style
        
        # Altura de fila
        ws.row_dimensions[row].height = 20
    
    # Ajustar anchos de columnas
    ws.column_dimensions['A'].width = 14
    ws.column_dimensions['B'].width = 12
    ws.column_dimensions['C'].width = 15
    ws.column_dimensions['D'].width = 15
    ws.column_dimensions['E'].width = 15
    ws.column_dimensions['F'].width = 25
    
    # Guardar en memoria
    buffer = BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer


def enviar_turno_email(empleado_id, grupo, cargo, fecha_inicio, fecha_fin, usuario_solicitante):
    """Envía email con turnos a un empleado específico"""
    empleado = None
    try:
        # Obtener empleado
        empleado = Empleado.objects.get(cod_empleado=empleado_id)
        
        # Validar email
        if not empleado.email_empresa:
            return {'success': False, 'error': 'Empleado sin email registrado'}
        
        # Obtener turnos
        turnos_query = AsignacionTurnoHistorica.objects.filter(
            empleado_id=empleado_id,
            fecha__gte=fecha_inicio,
            fecha__lte=fecha_fin
        ).order_by('fecha')
        
        turnos_data = [{'fecha': t.fecha, 'turno': t.turno} for t in turnos_query]
        
        if not turnos_data:
            return {'success': False, 'error': 'No hay turnos en el período especificado'}
        
        # Cargar horarios de turnos
        import logging
        logger = logging.getLogger(__name__)
        
        # Normalizar grupo (sin tildes para que coincida con hojas Excel)
        grupo_normalizado = grupo.replace('ó', 'o').replace('í', 'i').replace('á', 'a')
        
        logger.info(f"[ENVIO] Cargando horarios para grupo: '{grupo}' (normalizado: '{grupo_normalizado}')")
        horarios_turnos = cargar_horarios_turnos(grupo_normalizado)
        logger.info(f"[ENVIO] Horarios cargados: {len(horarios_turnos)} turnos")
        
        if not horarios_turnos:
            logger.error(f"[ENVIO] ⚠️ No se pudieron cargar horarios para grupo '{grupo_normalizado}'")
        
        # Generar contenido
        html_content = generar_html_email(empleado, turnos_data, horarios_turnos, fecha_inicio, fecha_fin)
        excel_buffer = generar_excel_adjunto(empleado, turnos_data, horarios_turnos, fecha_inicio, fecha_fin)
        
        # Crear email
        meses = {
            1: 'Enero', 2: 'Febrero', 3: 'Marzo', 4: 'Abril',
            5: 'Mayo', 6: 'Junio', 7: 'Julio', 8: 'Agosto',
            9: 'Septiembre', 10: 'Octubre', 11: 'Noviembre', 12: 'Diciembre'
        }
        mes_nombre = f"{meses[fecha_inicio.month]} {fecha_inicio.year}"
        asunto = f"Programación de Turnos - {mes_nombre}"
        
        email = EmailMessage(
            subject=asunto,
            body=html_content,
            from_email=settings.DEFAULT_FROM_EMAIL,
            to=[empleado.email_empresa]
        )
        email.content_subtype = "html"
        
        # Adjuntar Excel
        nombre_archivo = f"Turnos_{empleado.nombre_empleado.replace(' ', '_')}_{fecha_inicio.strftime('%Y%m')}_{fecha_fin.strftime('%Y%m')}.xlsx"
        email.attach(nombre_archivo, excel_buffer.read(), 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
        
        # Enviar
        email.send()
        
        # Registrar en BD
        EnvioTurno.objects.create(
            empleado_id=empleado_id,
            nombre_empleado=empleado.nombre_empleado,
            email=empleado.email_empresa,
            grupo=grupo,
            cargo=cargo,
            fecha_inicio=fecha_inicio,
            fecha_fin=fecha_fin,
            estado='enviado',
            usuario_solicitante=usuario_solicitante,
            total_dias_enviados=len(turnos_data)
        )
        
        return {'success': True, 'email': empleado.email_empresa}
        
    except Empleado.DoesNotExist:
        return {'success': False, 'error': 'Empleado no encontrado'}
    except Exception as e:
        # Registrar fallo
        try:
            EnvioTurno.objects.create(
                empleado_id=empleado_id,
                nombre_empleado=empleado.nombre_empleado if empleado else '',
                email=empleado.email_empresa if empleado and empleado.email_empresa else '',
                grupo=grupo,
                cargo=cargo,
                fecha_inicio=fecha_inicio,
                fecha_fin=fecha_fin,
                estado='fallido',
                error_mensaje=str(e),
                usuario_solicitante=usuario_solicitante,
                total_dias_enviados=0
            )
        except:
            pass
        
        return {'success': False, 'error': str(e)}


