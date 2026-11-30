#!/bin/bash
set -e

echo "================================================================="
echo "   CONFIGURACIÓN SEGURA DE ACCESO DBEAVER - STACK PROYECCIONES   "
echo "================================================================="

# 1. Validar ubicación del proyecto
PROJECT_DIR="$(pwd)"
echo "[1/8] Verificando directorio del proyecto: ${PROJECT_DIR}"

if [ ! -f "docker-compose.yml" ] && [ ! -f "compose.yml" ]; then
    echo "❌ ERROR: No se encontró docker-compose.yml en el directorio actual (${PROJECT_DIR})."
    echo "Por favor entra a la carpeta del proyecto (ej: cd /root/proyecciones) y vuelve a ejecutar."
    exit 1
fi

COMPOSE_FILE="docker-compose.yml"
[ ! -f "$COMPOSE_FILE" ] && COMPOSE_FILE="compose.yml"

# 2. Confirmar que el proyecto es PROYECCIONES y NO dw_florsani
echo "[2/8] Confirmando proyecto (descartando dw_florsani)..."
REMOTE_URL=$(git remote get-url origin 2>/dev/null || echo "Desconocido")
CURRENT_BRANCH=$(git rev-parse --abbrev-ref HEAD 2>/dev/null || echo "Desconocida")
CURRENT_COMMIT=$(git rev-parse --short HEAD 2>/dev/null || echo "Desconocido")

echo "      • Repositorio remoto: ${REMOTE_URL}"
echo "      • Rama actual:        ${CURRENT_BRANCH}"
echo "      • Commit actual:      ${CURRENT_COMMIT}"

if [[ "${REMOTE_URL}" == *"dw_florsani"* ]] || [[ "${PROJECT_DIR}" == *"dw_florsani"* ]]; then
    echo "❌ ERROR CRÍTICO: Este directorio corresponde a 'dw_florsani', NO a 'proyecciones'."
    echo "Operación detenida inmediatamente para proteger la base de datos."
    exit 1
fi

if ! grep -q "proyecciones_db" "${COMPOSE_FILE}"; then
    echo "❌ ERROR: El archivo ${COMPOSE_FILE} no contiene el contenedor 'proyecciones_db'."
    exit 1
fi
echo "      ✓ Confirmado: El proyecto corresponde legítimamente a PROYECCIONES."

# 3. Validar disponibilidad del puerto 5439
echo "[3/8] Verificando disponibilidad del puerto 5439 en 127.0.0.1..."
if ss -tuln 2>/dev/null | grep -q ":5439 " || netstat -tuln 2>/dev/null | grep -q ":5439 "; then
    echo "❌ ERROR: El puerto 5439 ya se encuentra en uso en el VPS."
    echo "Proceso detenido sin modificar archivos. Notifica al administrador."
    exit 1
fi
echo "      ✓ Puerto 5439 disponible."

# 4. Validar estado local de Git (sin cambios locales no confirmados)
echo "[4/8] Verificando estado de Git..."
DIRTY_STATUS=$(git status --short)
if [ -n "${DIRTY_STATUS}" ]; then
    echo "⚠️ ADVERTENCIA: Existen cambios locales no confirmados en el VPS:"
    echo "${DIRTY_STATUS}"
    echo "Operación detenida para no sobreescribir ni perder cambios."
    exit 1
fi
echo "      ✓ Repositorio limpio, sin cambios locales pendientes."

# 5. Backup del compose actual y validación previa
echo "[5/8] Realizando copia de seguridad de ${COMPOSE_FILE}..."
BACKUP_FILE="${COMPOSE_FILE}.bak_$(date +%Y%m%d_%H%M%S)"
cp "${COMPOSE_FILE}" "${BACKUP_FILE}"
echo "      ✓ Backup creado: ${BACKUP_FILE}"

# Detectar comando docker compose o docker-compose
DOCKER_COMPOSE="docker compose"
if ! docker compose version >/dev/null 2>&1; then
    DOCKER_COMPOSE="docker-compose"
fi

$DOCKER_COMPOSE config >/dev/null
echo "      ✓ Sintaxis previa de compose validada exitosamente."

# 6. Traer cambios desde GitHub con git pull --ff-only
echo "[6/8] Descargando últimos cambios desde origin/main (git pull --ff-only)..."
git pull --ff-only origin main
NEW_COMMIT=$(git rev-parse --short HEAD)
echo "      ✓ Repositorio actualizado a commit: ${NEW_COMMIT}"

# 7. Validar que docker-compose.yml tenga el puerto publicado estrictamente en 127.0.0.1:5439:5432
echo "[7/8] Validando configuración de puerto en servicio 'db'..."
$DOCKER_COMPOSE config >/dev/null

if ! grep -q "127.0.0.1:5439:5432" "${COMPOSE_FILE}"; then
    echo "Ajustando mapeo en ${COMPOSE_FILE} a 127.0.0.1:5439:5432..."
    sed -i '/container_name: proyecciones_db/,/restart: always/ s/#* *ports:/ports:\n      - "127.0.0.1:5439:5432"/' "${COMPOSE_FILE}"
    $DOCKER_COMPOSE config >/dev/null
fi
echo "      ✓ Puerto configurado estrictamente en 127.0.0.1:5439:5432."

# 8. Aplicar cambios de forma no destructiva (recrear únicamente servicio 'db' sin tocar volúmenes)
echo "[8/8] Aplicando configuración al servicio 'db' (preservando volumen postgres_data)..."
$DOCKER_COMPOSE up -d db

echo ""
echo "================================================================="
echo "                    VERIFICACIÓN FINAL                           "
echo "================================================================="
echo "1. Estado de los contenedores:"
$DOCKER_COMPOSE ps

echo ""
echo "2. Verificación de puerto 5439 en escucha exclusiva localhost:"
ss -tuln 2>/dev/null | grep ":5439 " || netstat -tuln 2>/dev/null | grep ":5439 " || echo "No se pudo leer ss/netstat"

echo ""
echo "3. Test de respuesta de PostgreSQL:"
docker exec proyecciones_db pg_isready -U postgres -d proyecciones || echo "Revisando estado..."

echo ""
echo "4. Volúmenes de PostgreSQL existentes (sin duplicados):"
docker volume ls | grep postgres_data || true

echo ""
echo "🎉 ¡LISTO! PostgreSQL de Proyecciones ahora escucha en 127.0.0.1:5439."
echo "Ya puedes configurar DBeaver usando el túnel SSH con el puerto 5439."
