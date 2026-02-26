<!-- d64c1b32-b839-497e-82e7-b0e846948cd4 dc48653b-b85f-427a-916d-526730287a9e -->
# Integración de Descarga de SharePoint

## Objetivo

Descargar automáticamente archivos Excel de vacaciones e incapacidades desde SharePoint cuando los checkboxes estén marcados y se presione el botón "Empezar".

## Configuración Requerida

### 1. Credenciales de Azure AD/SharePoint

Agregar al archivo `.env`:

- `SHAREPOINT_CLIENT_ID`: ID de la aplicación registrada en Azure AD
- `SHAREPOINT_CLIENT_SECRET`: Secret de la aplicación
- `SHAREPOINT_TENANT_ID`: ID del tenant de Azure
- `SHAREPOINT_SITE_URL`: URL base del sitio de SharePoint

### 2. URLs de Archivos

Configurar las URLs directas a los archivos de SharePoint:

- URL de vacaciones proporcionada
- URL de incapacidades (pendiente de confirmar)

## Implementación Técnica

### 1. Instalar Dependencias

Agregar a `requirements.txt`:

- `office365-rest-python-client`: Para conectarse a SharePoint
- `msal`: Para autenticación con Azure AD

### 2. Crear Módulo de SharePoint (`asignador_turnos/sharepoint_utils.py`)

- Función para autenticación con Azure AD usando MSAL
- Función para descargar archivos desde SharePoint usando las URLs configuradas
- Manejo de errores y reintentos
- Compatibilidad con WSL y Linux

### 3. Modificar `views.py`

En la función `procesar_distribucion()`:

- Detectar si los checkboxes están marcados
- Llamar a la función de descarga de SharePoint antes de procesar
- Guardar archivos en `asignador_turnos/data/`
- Manejar errores de conexión/descarga

### 4. Documentación

Incluir instrucciones en el código sobre cómo:

- Registrar una aplicación en Azure AD
- Obtener los permisos necesarios (Sites.Read.All o Files.Read.All)
- Configurar las variables de entorno

## Archivos a Modificar

- `/mnt/c/users/daniel.cardenas/Projects/Malla_turnos_v2/requirements.txt`
- `/mnt/c/users/daniel.cardenas/Projects/Malla_turnos_v2/.env`
- `/mnt/c/users/daniel.cardenas/Projects/Malla_turnos_v2/asignador_turnos/views.py`

## Archivos a Crear

- `/mnt/c/users/daniel.cardenas/Projects/Malla_turnos_v2/asignador_turnos/sharepoint_utils.py`

## Consideraciones

- Las URLs de SharePoint compartidas deben convertirse a rutas de API válidas
- La autenticación funcionará tanto en WSL como en Linux servidor
- Los archivos se descargarán solo cuando los checkboxes correspondientes estén marcados
- Implementar logging para depuración de conexiones

### To-dos

- [ ] Agregar dependencias de SharePoint (office365-rest-python-client, msal) a requirements.txt
- [ ] Crear módulo sharepoint_utils.py con funciones de autenticación y descarga
- [ ] Documentar las variables de entorno necesarias para SharePoint
- [ ] Integrar la descarga de SharePoint en la función procesar_distribucion de views.py
- [ ] Validar que la descarga funcione correctamente con los checkboxes