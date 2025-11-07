from django.urls import path
from . import views

urlpatterns = [
    path('', views.MyView, name='index'),
    path('obtener-turnos/', views.obtener_turnos, name='obtener_turnos'),
]

