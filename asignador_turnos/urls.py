from django.urls import path
from . import views

urlpatterns = [
    path('', views.MyView, name='index'),
    path('obtener-turnos/', views.obtener_turnos, name='obtener_turnos'),
    path('descargar-formato/<str:tipo>/', views.descargar_formato_excel, name='descargar_formato_excel'),
    path('calcular-rotacion/', views.calcular_rotacion_periodo, name='calcular_rotacion_periodo'),
    path('consultar-asignaciones/', views.consultar_asignaciones, name='consultar_asignaciones'),
    path('obtener-opciones-empleados/', views.obtener_opciones_empleados, name='obtener_opciones_empleados'),
    path('generar-malla-turnos/', views.generar_malla_turnos, name='generar_malla_turnos'),
    path('guardar-malla-completa/', views.guardar_malla_completa, name='guardar_malla_completa'),
    path('procesar-archivo-historico/', views.procesar_archivo_historico, name='procesar_archivo_historico'),
    # Rutas para envío de turnos por email
    path('envio-turnos/', views.vista_envio_turnos, name='envio_turnos'),
    path('api/empleados-para-envio/', views.obtener_empleados_para_envio, name='empleados_para_envio'),
    path('api/enviar-turnos-masivo/', views.enviar_turnos_masivo, name='enviar_turnos_masivo'),
    path('api/historial-envios/', views.historial_envios, name='historial_envios'),
]

