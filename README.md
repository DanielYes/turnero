# Malla Turnos V2

Sistema de gestión y asignación de turnos para empleados desarrollado con Django.

## 📋 Descripción

Aplicación web para administrar la asignación de turnos del personal, con integración a base de datos empresarial PostgreSQL para sincronización automática de empleados.

## 🚀 Características

- Gestión de turnos por grupos y especialidades
- Sincronización automática con base de datos empresarial
- Consulta de días festivos
- Interfaz web responsive
- Actualización automática de empleados vía cron job

## 🛠️ Tecnologías

- Python 3.12+
- Django 5.2.7
- PostgreSQL 16
- SQLAlchemy
- Pandas
- uv (gestor de paquetes)

## 📦 Instalación

### Requisitos previos

- Python 3.12 o superior
- PostgreSQL 16
- uv instalado

### 1. Clonar el repositorio

```bash
git clone <url-del-repositorio>
cd Malla_turnos_v2
```

### 2. Instalar dependencias

```bash
uv sync
```

### 3. Configurar variables de entorno

Crear archivo `.env` en la raíz del proyecto:

```env
# Base de datos empresarial (solo lectura)
SQL_KEY=tu_password_empresarial

# Base de datos del sistema
PASSWORD_DB_TURNERO=tu_password_turnero
```

### 4. Configurar base de datos

Asegúrate de tener PostgreSQL corriendo y ejecuta:

```bash
# Conectarse a PostgreSQL
sudo -u postgres psql

# Crear base de datos y usuario
CREATE DATABASE turnero_db;
CREATE USER django_user WITH PASSWORD 'tu_password';
GRANT ALL PRIVILEGES ON DATABASE turnero_db TO django_user;
GRANT ALL ON SCHEMA public TO django_user;
\q
```

### 5. Ejecutar migraciones

```bash
uv run python manage.py migrate
```

### 6. Sincronizar empleados

```bash
uv run python provisional.py
```

### 7. Ejecutar servidor de desarrollo

```bash
uv run python manage.py runserver 0.0.0.0:8000
```

## 🌐 Deployment en Producción

### 1. Instalar dependencias del sistema

```bash
sudo apt update
sudo apt install python3-pip python3-venv nginx
```

### 2. Instalar Gunicorn

```bash
uv pip install gunicorn
```

### 3. Colectar archivos estáticos

```bash
uv run python manage.py collectstatic --noinput
```

### 4. Configurar servicio systemd

Crear `/etc/systemd/system/malla_turnos.service`:

```ini
[Unit]
Description=Malla Turnos Django Application
After=network.target postgresql.service

[Service]
Type=notify
User=desarrollo
Group=desarrollo
WorkingDirectory=/home/desarrollo/Malla_turnos_v2
Environment="PATH=/home/desarrollo/Malla_turnos_v2/.venv/bin"
ExecStart=/home/desarrollo/Malla_turnos_v2/.venv/bin/gunicorn \
          --bind 0.0.0.0:8000 \
          --workers 4 \
          Malla_turnos_V2.wsgi:application

Restart=always
RestartSec=10

[Install]
WantedBy=multi-user.target
```

Activar servicio:

```bash
sudo systemctl daemon-reload
sudo systemctl enable malla_turnos
sudo systemctl start malla_turnos
```

### 5. Configurar Nginx

Crear `/etc/nginx/sites-available/malla_turnos`:

```nginx
server {
    listen 80;
    server_name 192.168.23.152;

    client_max_body_size 75M;

    location /static/ {
        alias /home/desarrollo/Malla_turnos_v2/staticfiles/;
    }

    location / {
        proxy_pass http://127.0.0.1:8000;
        proxy_set_header Host $host;
        proxy_set_header X-Real-IP $remote_addr;
        proxy_set_header X-Forwarded-For $proxy_add_x_forwarded_for;
    }
}
```

Activar:

```bash
sudo ln -s /etc/nginx/sites-available/malla_turnos /etc/nginx/sites-enabled/
sudo nginx -t
sudo systemctl restart nginx
```

### 6. Configurar firewall

```bash
sudo ufw allow 80/tcp
sudo ufw allow 443/tcp
```

## 🔄 Sincronización Automática

Para configurar la sincronización automática de empleados a las 2 AM:

```bash
# Editar crontab
crontab -e

# Agregar línea:
0 2 * * * cd /home/desarrollo/Malla_turnos_v2 && /home/desarrollo/Malla_turnos_v2/.venv/bin/uv run provisional.py >> logs/sync.log 2>&1
```

## 📁 Estructura del Proyecto

```
Malla_turnos_v2/
├── asignador_turnos/       # App principal
│   ├── data/              # Datos JSON (cargos, etc.)
│   ├── templates/         # Templates HTML
│   ├── views.py           # Vistas
│   └── models.py          # Modelos
├── Malla_turnos_V2/       # Configuración del proyecto
│   ├── settings.py        # Configuración
│   ├── urls.py            # URLs
│   └── wsgi.py            # WSGI
├── logs/                  # Logs de sincronización
├── provisional.py         # Script de sincronización
├── manage.py              # CLI de Django
├── pyproject.toml         # Dependencias
└── README.md
```

## 🔧 Configuración

### Base de datos empresarial

- Host: `10.0.22.11:5432`
- Base de datos: `GRMDW`
- Tablas: `DimEmpleados`, `DimDate`

### Base de datos del sistema

- Host: `192.168.23.152:5432` (o localhost en desarrollo)
- Base de datos: `turnero_db`
- Usuario: `django_user`

## 📊 Grupos y Especialidades

El sistema maneja 4 grupos principales:
- **Taller**: Técnicos mecánicos, eléctricos, carroceros, etc.
- **ITS**: Soporte técnico STS
- **Programación**: Auxiliares de programación y control
- **Infraestructura**: Técnicos de infraestructura eléctrica

## 🤝 Contribuir

1. Fork el proyecto
2. Crea una rama para tu feature (`git checkout -b feature/AmazingFeature`)
3. Commit tus cambios (`git commit -m 'Add some AmazingFeature'`)
4. Push a la rama (`git push origin feature/AmazingFeature`)
5. Abre un Pull Request

## 📝 Licencia

Este proyecto es de uso interno de la empresa.

## 👥 Autores

- Equipo de Desarrollo GRM

## 🐛 Reportar Problemas

Para reportar problemas o solicitar features, contacta al equipo de desarrollo.

