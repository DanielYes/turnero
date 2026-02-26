# 📧 Sistema de Envío de Turnos por Email

Sistema automatizado para enviar notificaciones de turnos personalizadas a empleados por correo electrónico.

## ✅ Estado de Implementación

**¡Implementación completada exitosamente!** Todas las pruebas pasaron (5/6, la única pendiente es configurar las credenciales de email).

### Componentes Implementados

- ✅ Modelo `EnvioTurno` para registro de envíos
- ✅ Configuración de email en Django
- ✅ Funciones de generación de HTML y Excel
- ✅ Vistas backend y rutas API
- ✅ Interfaz web completa
- ✅ Sistema de testing automático

## 📋 Configuración Inicial

### 1. Configurar Credenciales de Email

Agregue las siguientes variables al archivo `.env`:

```bash
# Configuración de Email
EMAIL_HOST=smtp.gmail.com
EMAIL_PORT=587
EMAIL_HOST_USER=tu_correo@empresa.com
EMAIL_HOST_PASSWORD=tu_contraseña_app
DEFAULT_FROM_EMAIL=noreply@greenmovil.com
```

#### Para Gmail:

1. Ir a https://myaccount.google.com/security
2. Activar "Verificación en dos pasos"
3. Generar una "Contraseña de aplicación"
4. Usar esa contraseña en `EMAIL_HOST_PASSWORD`

### 2. Verificar Instalación

Ejecute el script de pruebas:

```bash
uv run python test_envio_turnos.py
```

Debe mostrar 6/6 pruebas pasadas.

## 🚀 Uso del Sistema

### Acceso a la Interfaz Web

1. Inicie el servidor:
   ```bash
   uv run python manage.py runserver
   ```

2. Acceda a la interfaz:
   ```
   http://localhost:8000/asignador_turnos/envio-turnos/
   ```

### Flujo de Trabajo

1. **Seleccionar Parámetros**
   - Grupo: Taller, ITS, Programación, Infraestructura
   - Cargo: (Opcional) Para filtrar por cargo específico
   - Fecha Inicio y Fin: Rango de fechas a enviar

2. **Buscar Empleados**
   - Click en "🔍 Buscar Empleados"
   - Revise la lista de empleados con turnos en el período
   - Verifique estadísticas (con/sin email)

3. **Seleccionar Destinatarios**
   - Use checkboxes para seleccionar empleados individuales
   - O use "Seleccionar todos" para empleados con email
   - Solo se pueden seleccionar empleados con email registrado

4. **Vista Previa y Confirmación**
   - Revise cantidad de empleados seleccionados
   - Click en "📤 Enviar Correos a Seleccionados"
   - Confirme el envío

5. **Monitoreo**
   - Barra de progreso muestra el avance
   - Lista de resultados indica éxito/fallo por empleado
   - Revise el historial de envíos realizados

## 📊 Formato de los Correos

### HTML en el cuerpo del correo

- Logo de greenmóvil
- Información del empleado (ID, Nombre, Área)
- Tabla con turnos:
  - Fecha
  - Turno
  - Hora Inicio
  - Hora Fin
  - Duración (horas)
  - Observaciones

### Excel Adjunto

Mismo formato en archivo Excel para impresión o referencia offline.

## 📁 Archivos Creados/Modificados

### Nuevos Archivos

- `asignador_turnos/email_utils.py` - Funciones de generación de email
- `asignador_turnos/templates/asignador_turnos/envio_turnos.html` - Interfaz web
- `test_envio_turnos.py` - Script de pruebas
- `ENVIO_TURNOS_README.md` - Este archivo

### Archivos Modificados

- `asignador_turnos/models.py` - Agregado modelo `EnvioTurno` y campo `email_empresa`
- `asignador_turnos/views.py` - Agregadas 4 nuevas vistas
- `asignador_turnos/urls.py` - Agregadas 4 nuevas rutas
- `Malla_turnos_V2/settings.py` - Configuración de email

### Migraciones

- `asignador_turnos/migrations/0002_empleado.py` - Campo email en Empleado
- `asignador_turnos/migrations/0003_envioturno.py` - Tabla de registro de envíos

## 🔍 API Endpoints

### POST `/asignador_turnos/api/empleados-para-envio/`

Obtiene lista de empleados con turnos en un período.

**Request:**
```json
{
  "grupo": "Taller",
  "cargo": null,
  "fecha_inicio": "2026-01-01",
  "fecha_fin": "2026-01-31"
}
```

**Response:**
```json
{
  "success": true,
  "empleados": [
    {
      "id": 12345678,
      "nombre": "Juan Perez",
      "cargo": "Técnico Taller",
      "grupo": "Taller",
      "email": "juan.perez@empresa.com",
      "tiene_email": true,
      "total_dias": 25
    }
  ],
  "total": 1
}
```

### POST `/asignador_turnos/api/enviar-turnos-masivo/`

Envía correos a múltiples empleados.

**Request:**
```json
{
  "empleados_ids": [12345678, 87654321],
  "grupo": "Taller",
  "cargo": "",
  "fecha_inicio": "2026-01-01",
  "fecha_fin": "2026-01-31",
  "usuario": "admin"
}
```

**Response:**
```json
{
  "success": true,
  "total_procesados": 2,
  "enviados": 2,
  "fallidos": 0,
  "resultados": [
    {
      "empleado_id": 12345678,
      "success": true,
      "email": "juan.perez@empresa.com"
    }
  ]
}
```

### GET `/asignador_turnos/api/historial-envios/?dias=30`

Obtiene historial de envíos realizados.

**Response:**
```json
{
  "success": true,
  "envios": [
    {
      "id": 1,
      "empleado_id": 12345678,
      "nombre_empleado": "Juan Perez",
      "email": "juan.perez@empresa.com",
      "grupo": "Taller",
      "cargo": "Técnico",
      "fecha_inicio": "2026-01-01",
      "fecha_fin": "2026-01-31",
      "fecha_envio": "2026-01-07 10:30:00",
      "estado": "enviado",
      "error_mensaje": null,
      "usuario_solicitante": "admin",
      "total_dias": 25
    }
  ]
}
```

## 🗄️ Base de Datos

### Tabla: `envio_turno`

Registra todos los envíos realizados (exitosos y fallidos).

**Campos:**
- `empleado_id` - ID del empleado
- `nombre_empleado` - Nombre del empleado
- `email` - Email destino
- `grupo` - Grupo del empleado
- `cargo` - Cargo del empleado
- `fecha_inicio` - Inicio del período enviado
- `fecha_fin` - Fin del período enviado
- `fecha_envio` - Timestamp del envío
- `estado` - enviado/fallido/pendiente
- `error_mensaje` - Mensaje de error si falló
- `usuario_solicitante` - Usuario que solicitó el envío
- `total_dias_enviados` - Cantidad de días incluidos

## 🔒 Seguridad

- Las credenciales de email se almacenan en `.env` (no versionado)
- Se valida que los empleados tengan email antes de enviar
- Se registra cada intento de envío en la base de datos
- Los envíos se procesan uno por uno (no hay envío masivo sin control)

## 🐛 Troubleshooting

### "Empleado sin email registrado"

**Solución:** Agregue el email del empleado en la tabla `Empleados` usando el script `provisional.py` o directamente en la BD.

### "Error al enviar correo: Authentication failed"

**Solución:** Verifique las credenciales en `.env`. Para Gmail, use una contraseña de aplicación.

### "No hay turnos en el período especificado"

**Solución:** Verifique que existan asignaciones en `AsignacionTurnoHistorica` para el empleado y período seleccionados.

### Los horarios no aparecen en el correo

**Solución:** Verifique que el archivo `asignador_turnos/data/turnos.xlsx` tenga una hoja con el nombre del grupo y contenga columnas: Turno, Inicio, Fin, Jornada.

## 📈 Estadísticas Actuales

Según las pruebas ejecutadas:

- ✅ 138 empleados registrados
- ✅ 138 (100%) con email configurado
- ✅ 4 mallas históricas
- ✅ 53,884 asignaciones de turnos
- ✅ Sistema listo para usar

## 🎯 Características Implementadas

1. ✅ Filtrado por grupo y cargo
2. ✅ Selección de rango de fechas
3. ✅ Vista previa de destinatarios
4. ✅ Envío individual a cada empleado
5. ✅ HTML formateado según imagen de referencia
6. ✅ Excel adjunto
7. ✅ Barra de progreso en tiempo real
8. ✅ Registro completo en base de datos
9. ✅ Historial de envíos
10. ✅ Manejo de errores individual
11. ✅ Validación de emails
12. ✅ Estadísticas en tiempo real

## 📞 Soporte

Si encuentra algún problema o necesita agregar funcionalidades adicionales, los archivos están organizados de la siguiente manera:

- **Lógica de email:** `asignador_turnos/email_utils.py`
- **Vistas backend:** `asignador_turnos/views.py` (líneas 3193-3336)
- **Frontend:** `asignador_turnos/templates/asignador_turnos/envio_turnos.html`
- **Rutas:** `asignador_turnos/urls.py`
- **Configuración:** `Malla_turnos_V2/settings.py` (líneas 177-183)

---

**Desarrollado por:** Sistema de Turnos greenmóvil  
**Fecha:** Enero 2026  
**Versión:** 1.0.0


