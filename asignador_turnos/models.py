from django.db import models
from django.core.validators import MinValueValidator


class MallaTurnosHistorica(models.Model):
    """
    Almacena metadatos de mallas de turnos históricas.
    Cada malla representa una asignación de turnos para un período específico.
    """
    # Información básica
    nombre = models.CharField(
        max_length=200,
        help_text="Nombre descriptivo de la malla (ej: 'Malla Taller Enero-Agosto 2025')"
    )
    fecha_creacion = models.DateTimeField(auto_now_add=True)
    fecha_modificacion = models.DateTimeField(auto_now=True)
    
    # Período de la malla
    fecha_inicio = models.DateField(help_text="Fecha de inicio del período de la malla")
    fecha_fin = models.DateField(help_text="Fecha de fin del período de la malla")
    
    # Grupo al que pertenece esta malla
    grupo = models.CharField(
        max_length=100,
        help_text="Grupo de trabajo (Taller, ITS, Programación, Infraestructura)"
    )
    
    # Archivo original (opcional, para referencia)
    archivo_original = models.FileField(
        upload_to='archivos_historicos/mallas/',
        null=True,
        blank=True,
        help_text="Archivo Excel original de la malla"
    )
    
    # Metadatos adicionales
    total_empleados = models.IntegerField(
        default=0,
        validators=[MinValueValidator(0)],
        help_text="Número total de empleados en la malla"
    )
    total_empleados_activos = models.IntegerField(
        default=0,
        validators=[MinValueValidator(0)],
        help_text="Número de empleados activos en la malla (basado en columna Estado)"
    )
    usuario_creador = models.CharField(
        max_length=100,
        null=True,
        blank=True,
        help_text="Usuario que creó/importó la malla"
    )
    notas = models.TextField(
        blank=True,
        help_text="Notas adicionales sobre la malla"
    )
    activa = models.BooleanField(
        default=True,
        help_text="Indica si la malla está activa o archivada"
    )
    
    class Meta:
        db_table = 'malla_turnos_historica'
        verbose_name = 'Malla de Turnos Histórica'
        verbose_name_plural = 'Mallas de Turnos Históricas'
        ordering = ['-fecha_creacion']
        indexes = [
            models.Index(fields=['fecha_creacion']),
            models.Index(fields=['fecha_inicio', 'fecha_fin']),
            models.Index(fields=['grupo']),
            models.Index(fields=['activa']),
        ]
        constraints = [
            models.UniqueConstraint(
                fields=['grupo', 'activa'],
                condition=models.Q(activa=True),
                name='una_malla_activa_por_grupo'
            )
        ]
    
    def __str__(self):
        return f"{self.nombre} ({self.fecha_inicio} - {self.fecha_fin})"
    
    def get_total_dias(self):
        """Retorna el número total de días en el período"""
        return (self.fecha_fin - self.fecha_inicio).days + 1


class AsignacionTurnoHistorica(models.Model):
    """
    Almacena las asignaciones diarias de turnos para cada empleado en una malla histórica.
    Cada registro representa un día específico con el turno asignado a un empleado.
    """
    # Relación con la malla
    malla = models.ForeignKey(
        MallaTurnosHistorica,
        on_delete=models.CASCADE,
        related_name='asignaciones',
        help_text="Malla histórica a la que pertenece esta asignación"
    )
    
    # Información del empleado
    empleado_id = models.BigIntegerField(
        help_text="ID del empleado (cédula o identificador único)"
    )
    nombre_empleado = models.CharField(
        max_length=200,
        help_text="Nombre completo del empleado"
    )
    cargo = models.CharField(
        max_length=200,
        help_text="Cargo o especialidad del empleado"
    )
    
    # Asignación del turno
    fecha = models.DateField(
        help_text="Fecha de la asignación"
    )
    turno = models.CharField(
        max_length=10,
        help_text="Código del turno asignado (T1, T13, T18, T19, T14, DES, etc.)"
    )
    
    class Meta:
        db_table = 'asignacion_turno_historica'
        verbose_name = 'Asignación de Turno Histórica'
        verbose_name_plural = 'Asignaciones de Turnos Históricas'
        ordering = ['malla', 'empleado_id', 'fecha']
        indexes = [
            models.Index(fields=['malla', 'fecha']),
            models.Index(fields=['empleado_id', 'fecha']),
            models.Index(fields=['fecha', 'turno']),
            models.Index(fields=['malla', 'empleado_id']),
        ]
        # Evitar duplicados: un empleado no puede tener dos turnos el mismo día en la misma malla
        unique_together = [['malla', 'empleado_id', 'fecha']]
    
    def __str__(self):
        return f"{self.nombre_empleado} - {self.fecha} - {self.turno}"
    
    def es_descanso(self):
        """Retorna True si el turno es descanso"""
        return self.turno.upper() == 'DES'


class Empleado(models.Model):
    """
    Modelo para la tabla Empleados en turnero_db.
    Esta tabla se sincroniza externamente, por lo que managed=False.
    """
    cod_empleado = models.BigIntegerField(
        primary_key=True,
        db_column='CodEmpleado',
        help_text="Código único del empleado (cédula o identificador)"
    )
    grupo = models.CharField(
        max_length=100,
        db_column='Grupo',
        help_text="Grupo de trabajo (Taller, ITS, Programacion, Infraestructura)"
    )
    cargo = models.CharField(
        max_length=200,
        db_column='Cargo',
        help_text="Cargo o especialidad del empleado"
    )
    nombre_empleado = models.CharField(
        max_length=200,
        db_column='NombreEmpleado',
        help_text="Nombre completo del empleado"
    )
    email_empresa = models.EmailField(
        max_length=255,
        db_column='EmailEmpresa',
        null=True,
        blank=True,
        help_text="Email corporativo del empleado"
    )
    
    class Meta:
        db_table = 'Empleados'
        verbose_name = 'Empleado'
        verbose_name_plural = 'Empleados'
        managed = False  # La tabla ya existe y se sincroniza externamente
        ordering = ['nombre_empleado', 'cod_empleado']
        indexes = [
            models.Index(fields=['cod_empleado'], name='empleados_cod_idx'),
            models.Index(fields=['grupo'], name='empleados_grupo_idx'),
            models.Index(fields=['cargo'], name='empleados_cargo_idx'),
            models.Index(fields=['grupo', 'cargo'], name='empleados_grupo_cargo_idx'),
        ]
    
    def __str__(self):
        return f"{self.nombre_empleado} ({self.cod_empleado})"


class EnvioTurno(models.Model):
    """Registro de envíos de turnos por email"""
    empleado_id = models.BigIntegerField(db_index=True)
    nombre_empleado = models.CharField(max_length=200)
    email = models.EmailField()
    grupo = models.CharField(max_length=100)
    cargo = models.CharField(max_length=200)
    fecha_inicio = models.DateField()
    fecha_fin = models.DateField()
    fecha_envio = models.DateTimeField(auto_now_add=True)
    estado = models.CharField(
        max_length=20,
        choices=[
            ('enviado', 'Enviado'),
            ('fallido', 'Fallido'),
            ('pendiente', 'Pendiente')
        ],
        default='pendiente'
    )
    error_mensaje = models.TextField(blank=True, null=True)
    usuario_solicitante = models.CharField(max_length=100)
    total_dias_enviados = models.IntegerField(default=0)
    
    class Meta:
        db_table = 'envio_turno'
        verbose_name = 'Envío de Turno'
        verbose_name_plural = 'Envíos de Turnos'
        ordering = ['-fecha_envio']
        indexes = [
            models.Index(fields=['fecha_envio']),
            models.Index(fields=['empleado_id', 'fecha_envio']),
            models.Index(fields=['estado'])
        ]
    
    def __str__(self):
        return f"{self.nombre_empleado} - {self.fecha_envio.strftime('%Y-%m-%d')} - {self.estado}"
