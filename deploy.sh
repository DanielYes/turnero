#!/bin/bash

# Script de deployment para Malla Turnos V2
# Ejecutar en el servidor después de hacer git pull

set -e  # Salir si hay algún error

echo "========================================="
echo "Deployment Malla Turnos V2"
echo "========================================="

# Colores
GREEN='\033[0;32m'
YELLOW='\033[1;33m'
NC='\033[0m' # No Color

# 1. Actualizar dependencias
echo -e "${YELLOW}1. Instalando/actualizando dependencias...${NC}"
if command -v uv &> /dev/null; then
    uv sync
else
    pip install -r requirements.txt
fi
echo -e "${GREEN}✓ Dependencias instaladas${NC}"

# 2. Ejecutar migraciones
echo -e "${YELLOW}2. Ejecutando migraciones...${NC}"
python manage.py migrate --noinput
echo -e "${GREEN}✓ Migraciones completadas${NC}"

# 3. Colectar archivos estáticos
echo -e "${YELLOW}3. Recolectando archivos estáticos...${NC}"
python manage.py collectstatic --noinput
echo -e "${GREEN}✓ Archivos estáticos recolectados${NC}"

# 4. Sincronizar empleados
echo -e "${YELLOW}4. Sincronizando empleados...${NC}"
python provisional.py
echo -e "${GREEN}✓ Empleados sincronizados${NC}"

# 5. Reiniciar servicio (si existe)
if systemctl is-active --quiet malla_turnos; then
    echo -e "${YELLOW}5. Reiniciando servicio...${NC}"
    sudo systemctl restart malla_turnos
    echo -e "${GREEN}✓ Servicio reiniciado${NC}"
else
    echo -e "${YELLOW}5. Servicio no encontrado (ejecutar manualmente si es necesario)${NC}"
fi

echo ""
echo -e "${GREEN}=========================================${NC}"
echo -e "${GREEN}Deployment completado exitosamente${NC}"
echo -e "${GREEN}=========================================${NC}"

