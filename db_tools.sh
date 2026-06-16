#!/bin/bash
# Утилита для работы с базой данных yamoch_remont
# Использование:
#   ./db_tools.sh backup          — создать бекап
#   ./db_tools.sh restore <file>  — восстановить из бекапа
#   ./db_tools.sh migrate         — применить миграции (безопасно)
#   ./db_tools.sh sync            — полный цикл: бекап + миграции
#   ./db_tools.sh export          — экспорт данных в JSON (переносимый формат)
#   ./db_tools.sh import <file>   — импорт данных из JSON

DB_NAME="yamoch_remont"
DB_USER="yamoch_user"
DB_HOST="localhost"
DB_PORT="5432"
BACKUP_DIR="$(dirname "$0")/backups"
PROJECT_DIR="$(dirname "$0")"
TIMESTAMP=$(date +%Y%m%d_%H%M%S)

export PGPASSWORD="yamoch_pass_2026"

mkdir -p "$BACKUP_DIR"

case "$1" in
  backup)
    BACKUP_FILE="$BACKUP_DIR/backup_${TIMESTAMP}.sql"
    echo "Создаю бекап -> $BACKUP_FILE"
    pg_dump -h "$DB_HOST" -p "$DB_PORT" -U "$DB_USER" -d "$DB_NAME" \
      --no-owner --no-privileges --if-exists --clean \
      -f "$BACKUP_FILE"
    if [ $? -eq 0 ]; then
      echo "Бекап создан: $BACKUP_FILE"
      # Удалить бекапы старше 30 дней
      find "$BACKUP_DIR" -name "backup_*.sql" -mtime +30 -delete
    else
      echo "ОШИБКА при создании бекапа!"
      exit 1
    fi
    ;;

  restore)
    if [ -z "$2" ]; then
      echo "Укажите файл: ./db_tools.sh restore backups/backup_XXXX.sql"
      echo "Доступные бекапы:"
      ls -lt "$BACKUP_DIR"/backup_*.sql 2>/dev/null | head -10
      exit 1
    fi
    echo "ВНИМАНИЕ: это перезапишет текущую базу!"
    read -p "Продолжить? (y/n): " confirm
    if [ "$confirm" != "y" ]; then
      echo "Отменено."
      exit 0
    fi
    # Сначала бекап текущего состояния
    echo "Создаю бекап текущего состояния перед восстановлением..."
    pg_dump -h "$DB_HOST" -p "$DB_PORT" -U "$DB_USER" -d "$DB_NAME" \
      --no-owner --no-privileges \
      -f "$BACKUP_DIR/pre_restore_${TIMESTAMP}.sql"
    echo "Восстанавливаю из $2..."
    psql -h "$DB_HOST" -p "$DB_PORT" -U "$DB_USER" -d "$DB_NAME" -f "$2"
    if [ $? -eq 0 ]; then
      echo "База восстановлена."
    else
      echo "ОШИБКА при восстановлении!"
      exit 1
    fi
    ;;

  migrate)
    echo "Применяю миграции..."
    cd "$PROJECT_DIR"
    # Сначала бекап
    pg_dump -h "$DB_HOST" -p "$DB_PORT" -U "$DB_USER" -d "$DB_NAME" \
      --no-owner --no-privileges \
      -f "$BACKUP_DIR/pre_migrate_${TIMESTAMP}.sql"
    echo "Бекап перед миграцией: $BACKUP_DIR/pre_migrate_${TIMESTAMP}.sql"
    python manage.py migrate --run-syncdb
    if [ $? -eq 0 ]; then
      echo "Миграции применены успешно."
    else
      echo "ОШИБКА! Можно восстановить: ./db_tools.sh restore $BACKUP_DIR/pre_migrate_${TIMESTAMP}.sql"
      exit 1
    fi
    ;;

  sync)
    echo "=== Полная синхронизация ==="
    echo "1. Бекап..."
    "$0" backup
    echo ""
    echo "2. Миграции..."
    cd "$PROJECT_DIR"
    python manage.py migrate --run-syncdb
    if [ $? -eq 0 ]; then
      echo "=== Синхронизация завершена ==="
    else
      echo "ОШИБКА при миграции! Бекап сохранён в $BACKUP_DIR"
      exit 1
    fi
    ;;

  export)
    EXPORT_FILE="$BACKUP_DIR/data_${TIMESTAMP}.json"
    echo "Экспорт данных в JSON -> $EXPORT_FILE"
    cd "$PROJECT_DIR"
    python manage.py dumpdata repairs --indent 2 -o "$EXPORT_FILE"
    if [ $? -eq 0 ]; then
      echo "Данные экспортированы: $EXPORT_FILE"
      echo "Этот файл можно перенести на другую машину и импортировать."
    else
      echo "ОШИБКА при экспорте!"
      exit 1
    fi
    ;;

  import)
    if [ -z "$2" ]; then
      echo "Укажите файл: ./db_tools.sh import backups/data_XXXX.json"
      exit 1
    fi
    echo "Импорт данных из $2..."
    cd "$PROJECT_DIR"
    # Бекап перед импортом
    pg_dump -h "$DB_HOST" -p "$DB_PORT" -U "$DB_USER" -d "$DB_NAME" \
      --no-owner --no-privileges \
      -f "$BACKUP_DIR/pre_import_${TIMESTAMP}.sql"
    python manage.py loaddata "$2"
    if [ $? -eq 0 ]; then
      echo "Данные импортированы."
    else
      echo "ОШИБКА! Восстановление: ./db_tools.sh restore $BACKUP_DIR/pre_import_${TIMESTAMP}.sql"
      exit 1
    fi
    ;;

  *)
    echo "Использование: ./db_tools.sh {backup|restore|migrate|sync|export|import}"
    echo ""
    echo "  backup          — создать бекап базы (SQL)"
    echo "  restore <file>  — восстановить базу из бекапа"
    echo "  migrate         — бекап + применить Django миграции"
    echo "  sync            — полный цикл (бекап + миграции)"
    echo "  export          — экспорт данных в JSON"
    echo "  import <file>   — импорт данных из JSON"
    ;;
esac
