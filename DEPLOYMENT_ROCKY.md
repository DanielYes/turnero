# Guía de Despliegue para Malla Turnos V2 (Rocky Linux)

Esta guía detalla el proceso paso a paso para desplegar la aplicación Django "Malla Turnos V2" en un servidor con Rocky Linux, utilizando código fuente alojado en GitHub, Gunicorn como servidor de aplicaciones y Nginx como proxy inverso.

## Requisitos Previos

- Un servidor con Rocky Linux.
- Acceso SSH al servidor.
- Permisos de `sudo`.
- El repositorio en GitHub: `git@github.com:DanielYes/turnero.git`

---

## Fase 1: Preparación del Servidor e Instalación de Dependencias

1. **Actualizar el sistema e instalar paquetes base:**
   ```bash
   sudo dnf update -y
   sudo dnf install -y epel-release
   sudo dnf install -y python3.11 python3.11-devel python3.11-pip gcc gcc-c++
   sudo dnf install -y postgresql postgresql-devel nginx git
   ```

2. **Crear el usuario de la aplicación (si no existe):**
   ```bash
   # Crear el usuario usr_grm_dev y su grupo (si no existen)
   sudo useradd -m -d /home/usr_grm_dev -s /bin/bash usr_grm_dev
   ```

3. **Preparar el directorio de servicios:**
   ```bash
   sudo mkdir -p /services
   # Dar propiedad al usuario usr_grm_dev
   sudo chown -R usr_grm_dev:usr_grm_dev /services
   ```

---

## Fase 2: Configurar Acceso a GitHub y Descargar el Código

Para descargar el código de forma segura, configuraremos una llave SSH en el servidor y la agregaremos a GitHub (como Deploy Key o a tu cuenta).

1. **Cambiar al usuario de la aplicación:**
   ```bash
   sudo su - usr_grm_dev
   ```

2. **Generar una llave SSH:**
   *(Ejecutar siendo usr_grm_dev)*
   ```bash
   ssh-keygen -t ed25519 -C "servidor_rocky_deploy"
   # Presiona Enter a todo para dejar las opciones por defecto (sin contraseña para despliegues automatizados)
   ```

3. **Ver la llave pública y agregarla a GitHub:**
   ```bash
   cat ~/.ssh/id_ed25519.pub
   ```
   *Copia el texto que sale. Ve a GitHub -> Repositorio `DanielYes/turnero` -> Settings -> Deploy keys -> Add deploy key -> Pega la llave. (También puedes agregarla a tu perfil de GitHub en SSH Keys si prefieres).*

4. **Clonar el Repositorio:**
   *(Sigue siendo usr_grm_dev)*
   ```bash
   cd /services
   # Aceptar el fingerprint del servidor la primera vez:
   ssh-keyscan github.com >> ~/.ssh/known_hosts
   
   # Clonar el proyecto
   git clone git@github.com:DanielYes/turnero.git Malla_turnos_v2
   ```

---

## Fase 3: Entorno Virtual y Configuración de Django

1. **Crear el entorno virtual e instalar dependencias:**
   *(Sigue siendo usr_grm_dev)*
   ```bash
   cd /services/Malla_turnos_v2
   python3.11 -m venv .venv
   source .venv/bin/activate
   
   # Instalar dependencias (usando pip o uv según prefieras)
   pip install -r requirements.txt
   pip install gunicorn psycopg2  # Asegurarse de tener gunicorn
   ```

2. **Configurar el archivo `.env`:**
   ```bash
   nano .env
   ```
   *Asegúrate de agregar/modificar los valores para producción:*
   ```ini
   DEBUG=False
   SECRET_KEY='tu_clave_secreta_muy_segura'
   ALLOWED_HOSTS='127.0.0.1, localhost, <IP_DEL_SERVIDOR>'
   # Configuración de base de datos según lo tengas mapeado, ejemplo:
   DATABASE_URL=postgres://<usuario_db>:<password_db>@127.0.0.1:5432/<nombre_db>
   ```

3. **Ejecutar migraciones y recolectar estáticos:**
   ```bash
   python manage.py migrate
   python manage.py collectstatic --noinput
   ```

4. **Salir de la sesión del usuario (volver a tu usuario con sudo):**
   ```bash
   exit
   ```

---

## Fase 4: Configurar Gunicorn como Servicio de Systemd

Gunicorn mantendrá la aplicación corriendo en segundo plano.

1. **Crear el archivo del servicio:**
   ```bash
   sudo nano /etc/systemd/system/malla_turnos.service
   ```

2. **Contenido del servicio:**
   ```ini
   [Unit]
   Description=Gunicorn daemon for Malla Turnos V2
   After=network.target
   
   [Service]
   User=usr_grm_dev
   Group=usr_grm_dev
   WorkingDirectory=/services/Malla_turnos_v2
   
   # Si tu app no carga el .env automáticamente, descomenta la siguiente línea:
   # EnvironmentFile=/services/Malla_turnos_v2/.env
   
   # Ajustar Malla_turnos_V2.wsgi si la carpeta de config se llama diferente
   ExecStart=/services/Malla_turnos_v2/.venv/bin/gunicorn \
             --access-logfile - \
             --workers 3 \
             --bind unix:/services/Malla_turnos_v2/malla_turnos.sock \
             Malla_turnos_V2.wsgi:application
   
   [Install]
   WantedBy=multi-user.target
   ```

3. **Habilitar e iniciar Gunicorn:**
   ```bash
   sudo systemctl daemon-reload
   sudo systemctl start malla_turnos
   sudo systemctl enable malla_turnos
   
   # Verificar estado:
   sudo systemctl status malla_turnos
   ```

---

## Fase 5: Configurar Nginx, SELinux y Firewall

Nginx actuará de intermediario entre internet y tu aplicación Gunicorn.

1. **Configurar Nginx:**
   ```bash
   sudo nano /etc/nginx/conf.d/malla_turnos.conf
   ```

2. **Contenido para Nginx:**
   ```nginx
   server {
       listen 80;
       server_name <LA_IP_DEL_SERVIDOR>;  # Escribe la IP real sin corchetes
   
       location = /favicon.ico { access_log off; log_not_found off; }
       
       # Ruta a archivos estáticos
       location /static/ {
           alias /services/Malla_turnos_v2/staticfiles/;
       }
   
       # Ruta a archivos multimedia (opcional)
       location /media/ {
           alias /services/Malla_turnos_v2/media/;
       }
   
       # Redirigir tráfico a Gunicorn
       location / {
           proxy_set_header Host $host;
           proxy_set_header X-Real-IP $remote_addr;
           proxy_set_header X-Forwarded-For $proxy_add_x_forwarded_for;
           proxy_set_header X-Forwarded-Proto $scheme;
           proxy_pass http://unix:/services/Malla_turnos_v2/malla_turnos.sock;
       }
   }
   ```

3. **Permisos y SELinux (¡VITAL EN ROCKY LINUX!):**
   ```bash
   # Permitir que Nginx lea las carpetas del usuario
   sudo usermod -a -G usr_grm_dev nginx
   sudo chmod 710 /services
   sudo chmod 710 /services/Malla_turnos_v2
   
   # Permitir que Nginx se conecte a interfaces de red / sockets
   sudo setsebool -P httpd_can_network_connect 1
   
   # Configurar contextos de SELinux para el Socket y los estáticos
   sudo semanage fcontext -a -t httpd_sys_rw_content_t '/services/Malla_turnos_v2/malla_turnos\.sock'
   sudo restorecon -v '/services/Malla_turnos_v2/malla_turnos.sock'
   
   sudo semanage fcontext -a -t httpd_sys_content_t '/services/Malla_turnos_v2/staticfiles(/.*)?'
   sudo restorecon -Rv /services/Malla_turnos_v2/staticfiles/
   ```

4. **Habilitar firewall para el puerto 80 (HTTP):**
   ```bash
   sudo firewall-cmd --permanent --zone=public --add-service=http
   sudo firewall-cmd --reload
   ```

5. **Iniciar Nginx:**
   ```bash
   sudo nginx -t  # Verificar que la sintaxis esté bien
   sudo systemctl start nginx
   sudo systemctl enable nginx
   ```

---

## Fase 6: Actualizaciones Futuras

Ahora tu servidor está ejecutando la aplicación. Cuando hagas cambios en tu PC y los subas a GitHub, para actualizar producción solo harás:

```bash
sudo su - usr_grm_dev
cd /services/Malla_turnos_v2
git pull origin main
./deploy.sh
```

¡Listo! El servidor debería servir la aplicación a través de la IP por el puerto 80.
