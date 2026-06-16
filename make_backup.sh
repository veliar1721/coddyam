#!/bin/bash
# Скрипт создания резервной копии проекта

set -e

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
DATE=$(date +%Y%m%d_%H%M%S)
BACKUP_NAME="codd_backup_${DATE}"
BACKUP_DIR="${SCRIPT_DIR}/../backups"

mkdir -p "$BACKUP_DIR"

echo "=== Создание резервной копии: $BACKUP_NAME ==="

# 1. Дамп базы данных
echo "[1/2] Дамп базы данных..."

DB_CONTAINER="yamoch_db"

if docker ps --format '{{.Names}}' 2>/dev/null | grep -q "^${DB_CONTAINER}$"; then
    # Контейнер запущен — делаем свежий дамп
    docker exec "$DB_CONTAINER" \
        pg_dump -U yamoch_user -d yamoch_remont \
        > "${SCRIPT_DIR}/backup_db.sql"
    echo "      Дамп получен из Docker-контейнера ${DB_CONTAINER}"
elif [ -f "${SCRIPT_DIR}/backup_db.sql" ]; then
    echo "      Контейнер не запущен. Используется существующий backup_db.sql"
else
    echo "      ПРЕДУПРЕЖДЕНИЕ: контейнер не запущен и backup_db.sql не найден!"
fi

# 2. Архив всего проекта
echo "[2/2] Архивирование проекта..."
PROJECT_NAME=$(basename "$SCRIPT_DIR")
tar -czf "${BACKUP_DIR}/${BACKUP_NAME}.tar.gz" \
    --exclude="${PROJECT_NAME}/__pycache__" \
    --exclude="${PROJECT_NAME}/*/__pycache__" \
    --exclude="${PROJECT_NAME}/*/*/__pycache__" \
    --exclude="${PROJECT_NAME}/.git" \
    --exclude="${PROJECT_NAME}/.claude" \
    --exclude="${PROJECT_NAME}/*.log" \
    --exclude="${PROJECT_NAME}/backups" \
    --exclude="${PROJECT_NAME}/backup_db.sql" \
    -C "${SCRIPT_DIR}/.." \
    "$PROJECT_NAME"

echo ""
echo "=== Готово ==="
echo "Архив: ${BACKUP_DIR}/${BACKUP_NAME}.tar.gz"
echo "База:  ${SCRIPT_DIR}/backup_db.sql"
echo ""
echo "Размер архива: $(du -sh "${BACKUP_DIR}/${BACKUP_NAME}.tar.gz" | cut -f1)"
