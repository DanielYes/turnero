from django.db import models

# Create your models here.

class Empleado:
    """
    Representa un empleado con su información y restricciones.
    """
    def __init__(self, nombre, cargo, grupo, turnos, festivos, feriados):
        self.nombre = nombre
        self.cargo = cargo
        self.grupo = grupo
        self.turnos = turnos
        self.festivos = festivos
        self.feriados = feriados
        self.feriados = feriados