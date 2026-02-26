# Evaluación del proyecto Malla Turnos V2

Evaluación de estructura, organización y mejoras sugeridas.

---

## 1. Lo que está bien estructurado

### 1.1 Estructura Django estándar
- Proyecto con una app principal (`asignador_turnos`) y configuración en `Malla_turnos_V2/`.
- Uso de `path()` e `include()` en URLs.
- Migraciones organizadas y modelos con `Meta` (db_table, verbose_name, índices, constraints).

### 1.2 Modelos
- **MallaTurnosHistorica** y **AsignacionTurnoHistorica**: bien documentados, índices y constraint de “una malla activa por grupo”.
- **Empleado**: `managed = False` y `db_column` coherentes con tabla externa.
- **EnvioTurno**: estados claros e índices útiles para consultas.

### 1.3 Configuración y despliegue
- `python-dotenv` para variables de entorno.
- Logging configurado en `settings.py`.
- `deploy.sh` para despliegue repetible.
- README con instalación, variables de entorno y despliegue.

### 1.4 Utilidades modulares
- Lógica repartida en módulos: `calculo_malla.py`, `generar_mallla_utils.py`, `rotacion_utils.py`, `historico_utils.py`, `email_utils.py`.
- Comando de management `cargar_malla_historica` para cargar históricos por CLI.

### 1.5 Estáticos y plantillas
- Estáticos bajo `asignador_turnos/static/asignador_turnos/` (evita colisiones).
- Plantillas bajo `asignador_turnos/templates/asignador_turnos/`.

---

## 2. Problemas y riesgos

### 2.1 Seguridad
- **SECRET_KEY** en texto plano en `settings.py`. Debe venir de variable de entorno (p. ej. `os.getenv('SECRET_KEY')`) y nunca subirse al repositorio.
- **DEBUG = True** fijo. En producción debe ser `DEBUG = os.getenv('DEBUG', '0') == '1'` o similar.
- **ALLOWED_HOSTS** con patrón `'192.168.23.*'`; en Django 5 hay que usar una lista explícita o validación extra (los comodines no se soportan tal cual en todos los entornos).

### 2.2 Base de datos y fuentes de datos
- El proyecto usa **dos orígenes de datos**:
  - **Django/PostgreSQL** (`malla_turnos_db` en settings): modelos, migraciones, empleados (tabla `Empleados`), envíos, históricos.
  - **Otro PostgreSQL** (10.0.22.11, GRMDW) vía SQLAlchemy en `obtener_datos_iniciales()` para días festivos (`DimDate`).
- No está documentado en `settings.py`; conviene dejar claro en comentarios o en un README qué hace cada base.
- README menciona `turnero_db` pero en `settings.py` la base se llama `malla_turnos_db`; inconsistencia que puede confundir.

### 2.3 Archivo `views.py` demasiado grande
- **~3.381 líneas** y muchas responsabilidades (formulario inicial, cálculos, Excel, histórico, envío de emails, APIs).
- Dificulta mantenimiento, pruebas y lectura.
- **Recomendación:** dividir en submódulos, por ejemplo:
  - `views/__init__.py` (re-exporta lo que usan las URLs)
  - `views/index.py` (vista principal y `procesar_distribucion`)
  - `views/api_turnos.py` (obtener turnos, calcular rotación, consultar asignaciones, etc.)
  - `views/api_empleados.py` (opciones empleados, empleados para envío)
  - `views/malla.py` (generar malla, guardar malla, procesar histórico)
  - `views/envio_turnos.py` (vista envío, envío masivo, historial)
  - `views/archivos.py` (descargar formato Excel)
- O, alternativamente, usar **vistas basadas en clases** y servicios por dominio.

### 2.4 Nombres y convenciones
- **MyView** (PascalCase) no sigue convención Python (snake_case para funciones, p. ej. `index_view` o `vista_principal`).
- **generar_mallla_utils.py** tiene typo (tres “l”); debería ser `generar_malla_utils.py` (y actualizar todos los imports).
- **provisional.py** en la raíz indica “temporal”; si es el script de sincronización de empleados, mejor nombre sería `sync_empleados.py` o integrarlo como comando `manage.py sync_empleados` (y quitar la referencia a `provisional.py` en README y deploy).

### 2.5 Ruta a datos: mayúsculas/minúsculas
- En disco el archivo es **`Cargos.json`** (C mayúscula).
- En código se usa **`cargos.json`** (minúscula) en al menos tres sitios de `views.py`.
- En Linux (y en general en sistemas case-sensitive) esto puede provocar **FileNotFoundError**. Debe unificarse el nombre (por ejemplo, siempre `Cargos.json` y referenciarlo igual en código, o renombrar el archivo a `cargos.json` y actualizar referencias).

### 2.6 Admin y tests
- **admin.py**: no se registran modelos; no hay interfaz de administración para MallaTurnosHistorica, AsignacionTurnoHistorica, Empleado (solo lectura), EnvioTurno.
- **tests.py**: vacío (solo el placeholder de Django). No hay pruebas automáticas para lógica crítica (cálculo de malla, rotaciones, envío de emails).

### 2.7 Duplicación de lógica
- En `views.py` existe `procesar_hoja_historica()` y en el comando `cargar_malla_historica` hay un método `procesar_hoja()`. Si la lógica es la misma o muy similar, debería vivir en un solo lugar (p. ej. `historico_utils`) y ser llamada desde la vista y desde el comando.

### 2.8 Dependencias y entorno
- **pyproject.toml** declara `ortools` pero en **requirements.txt** (generado por uv) no aparece de forma directa; si se instala solo con `pip install -r requirements.txt` sin uv, podría faltar ortools. Tener en cuenta que el proyecto usa ortools en `generar_mallla_utils.py`.
- **main.py** en la raíz solo imprime un mensaje; si no se usa, puede eliminarse o documentarse como punto de entrada alternativo.

### 2.9 Template index.html muy grande
- El template principal tiene **miles de líneas** (HTML + mucho JavaScript inline). Recomendación: extraer JS a archivos estáticos (p. ej. en `static/asignador_turnos/js/`) y, si aplica, dividir en includes o bloques por sección para facilitar mantenimiento.

### 2.10 Variables de entorno no documentadas en un solo sitio
- Se usan: `PASSWORD_DB_TURNERO`, `SQL_KEY`, `EMAIL_HOST`, `EMAIL_PORT`, `EMAIL_HOST_USER`, `EMAIL_HOST_PASSWORD`, `DEFAULT_FROM_EMAIL`.
- No existe un `.env.example` en el repo (y `.env` está en `.gitignore`). Un `.env.example` con claves vacías y comentarios ayuda a quien clona el proyecto.

---

## 3. Resumen de mejoras sugeridas

| Prioridad | Mejora |
|-----------|--------|
| Alta | Sacar SECRET_KEY y DEBUG a variables de entorno. |
| Alta | Unificar nombre del JSON (Cargos.json vs cargos.json) y referencias en código. |
| Alta | Reducir tamaño de `views.py`: dividir en submódulos o vistas por dominio. |
| Media | Renombrar `generar_mallla_utils.py` → `generar_malla_utils.py` y actualizar imports. |
| Media | Renombrar `MyView` a algo como `vista_index` o `index`. |
| Media | Registrar modelos en `admin.py` (al menos MallaTurnosHistorica, EnvioTurno, y si aplica Empleado en solo lectura). |
| Media | Añadir tests (aunque sea para cálculo de malla y envío de emails). |
| Media | Documentar las dos bases de datos (Django vs GRMDW) en settings o README; alinear nombre de BD con README (malla_turnos_db vs turnero_db). |
| Media | Crear `.env.example` con todas las variables usadas. |
| Baja | Renombrar `provisional.py` a `sync_empleados.py` o convertirlo en comando `sync_empleados`. |
| Baja | Extraer JS del template a archivos estáticos y modularizar. |
| Baja | Eliminar o documentar `main.py` si no se usa. |
| Baja | Reutilizar una sola función para “procesar hoja histórica” entre vista y comando. |

---

## 4. Conclusión

El proyecto sigue en buena medida la estructura de un proyecto Django y tiene la lógica de negocio repartida en varios módulos de utilidades, lo cual es positivo. Los principales puntos a mejorar son: **seguridad de configuración** (SECRET_KEY, DEBUG), **tamaño y organización de vistas**, **consistencia de nombres** (archivos y rutas), **documentación de bases de datos y variables de entorno**, y **tests y admin** para hacer el sistema más mantenible y auditable. Aplicando las mejoras de prioridad alta y media se gana mucho en claridad y seguridad sin cambiar la funcionalidad actual.
