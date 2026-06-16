# Система учёта ямочного ремонта дорог — ГКУ НСО ЦОДД

Веб-приложение для ежедневного учёта дорожных работ: ямочный ремонт, работа техники, погрузка грязи/мусор. Позволяет вводить данные по организациям и сменам, формировать сводки за день/месяц/сезон/год и экспортировать отчёты в Excel.

## Возможности

- **Ямочный ремонт** — учёт объёмов по видам работ (кв.м, тонны) по организациям и районам.
- **Техника** — две подсистемы:
  - классическая (фиксированный набор показателей);
  - динамическая (настраиваемые единицы техники, колонки, подкатегории).
- **Мусор / погрузка грязи** — отчёт по сменам: мойка дорог/тротуаров/ООТ, карманы и парковки, очищено, ветки и т.д.
- **Сезоны** — разделение данных по сезонам с накопительными итогами.
- **Шаблоны** — шаблоны таблиц техники и мусора для быстрого заполнения.
- **Роли пользователей** — Admin, Moderator, Operator, User (группы Django).
- **Экспорт** — отчёты в Excel по дням, технике, мусору, сезону.

## Стек технологий

- **Backend:** Python 3.11, Django 4.2, Gunicorn
- **База данных:** PostgreSQL 15
- **Frontend:** Django Templates, Bootstrap 5, Bootstrap Icons
- **Экспорт:** openpyxl
- **Контейнеризация:** Docker, Docker Compose, Nginx

## Структура проекта

```
CODD-m/
├── yamoch_remont/          # настройки Django (settings, urls, wsgi)
├── repairs/                # основное приложение
│   ├── models.py           # модели данных
│   ├── models_equipment.py # модели динамической техники
│   ├── views.py            # представления
│   ├── views_auth.py       # авторизация
│   ├── urls.py             # маршруты
│   ├── admin.py            # админка
│   ├── admin_equipment.py  # админка техники
│   ├── permissions.py      # проверка ролей
│   ├── forms.py            # формы
│   ├── export_*.py         # модули экспорта в Excel
│   ├── season_report.py    # сезонный отчёт
│   ├── dynamic_equipment_api.py
│   ├── templatetags/       # кастомные фильтры шаблонов
│   └── management/commands/# init_data, init_groups
├── templates/              # HTML-шаблоны
├── static/                 # CSS, логотип, статика
├── docker-compose.yml      # Docker Compose
├── Dockerfile              # образ приложения
├── nginx.conf              # конфигурация Nginx
├── db_tools.sh             # скрипт бэкапа/восстановления/миграций БД
├── make_backup.sh          # создание полного архива проекта + дампа БД
├── requirements.txt        # Python-зависимости
└── manage.py               # точка входа Django
```

## Локальный запуск (для разработки)

### Требования

- Python 3.9+
- PostgreSQL 12+ (создана пустая база `yamoch_remont`)
- pip / venv

### Шаги

```bash
# 1. Перейти в папку проекта
cd /путь/до/CODD-m

# 2. Создать виртуальное окружение (рекомендуется)
python3 -m venv venv
source venv/bin/activate  # Windows: venv\Scripts\activate

# 3. Установить зависимости
pip install -r requirements.txt

# 4. Убедиться, что PostgreSQL запущен и база доступна.
#    По умолчанию приложение подключается к:
#    DB_NAME=yamoch_remont, DB_USER=yamoch_user,
#    DB_PASSWORD=yamoch_pass_2026, DB_HOST=localhost, DB_PORT=5432
#    При необходимости задайте переменные окружения.

# 5. Применить миграции
python manage.py migrate

# 6. Загрузить начальные данные (организации, виды работ) и группы пользователей
python manage.py init_data
python manage.py init_groups

# 7. Создать суперпользователя
python manage.py createsuperuser

# 8. Запустить dev-сервер
python manage.py runserver
```

Открыть в браузере: `http://127.0.0.1:8000/`

## Запуск через Docker на другом ПК

### Требования

- Docker Engine 20.10+
- Docker Compose 1.29+ (или `docker compose` v2)
- Порт 80 свободен на целевой машине

### Шаги

```bash
# 1. Скопировать проект на целевую машину (scp, флешка, архив)
# 2. Перейти в папку проекта
cd /путь/до/CODD-m

# 3. Собрать образы и запустить контейнеры
sudo docker-compose up -d --build
```

При первом запуске:
- скачаются образы PostgreSQL, Python, Nginx;
- соберётся образ приложения;
- применятся миграции и соберётся статика;
- запустится Gunicorn и Nginx.

Открыть в браузере: `http://localhost` или `http://<IP_машины>`.

### Остановка

```bash
sudo docker-compose down
```

### Полный сброс (удалит базу и тома)

```bash
sudo docker-compose down -v
```

### Инициализация БД из дампа при первом запуске Docker

Если нужно развернуть готовую базу, положите файл `backup_db.sql` в корень проекта и раскомментируйте в `docker-compose.yml` строку:

```yaml
volumes:
  - postgres_data:/var/lib/postgresql/data
  - ./backup_db.sql:/docker-entrypoint-initdb.d/01_backup.sql:ro
```

После этого запустите:

```bash
sudo docker-compose down -v
sudo docker-compose up -d --build
```

> Важно: PostgreSQL выполняет скрипты из `/docker-entrypoint-initdb.d/` только при создании нового тома.

## Первоначальная настройка после установки

После первого запуска (локально или в Docker) выполните:

1. Войдите под суперпользователем (`/admin/`).
2. В разделе **Пользователи** создайте учётные записи и назначьте группы:
   - **Admin** — полный доступ;
   - **Moderator** — управление организациями, сезонами, пользователями;
   - **Operator** — ввод и редактирование данных;
   - **User** — только просмотр.
3. В разделе **Организации** проверьте/дополните список подрядчиков.
4. В разделе **Виды работ** проверьте справочник.
5. В разделе **Сезоны** создайте активный сезон (без него не будут считаться накопительные итоги).

## Миграция базы данных

### Перенос структуры (миграции Django)

Если вы меняете модели на одной машине:

```bash
python manage.py makemigrations
python manage.py migrate
```

Для переноса на другую машину достаточно скопировать:
- папку `repairs/migrations/` (все файлы миграций);
- изменения в `repairs/models.py` и связанных модулях.

На целевой машине:

```bash
python manage.py migrate
```

> Никогда не удаляйте файлы миграций вручную без полного сброса базы.

### Перенос данных между машинами

**Способ 1 — SQL-дамп (рекомендуется для полной копии БД)**

На машине-источнике:

```bash
./db_tools.sh backup
```

Файл появится в `backups/backup_YYYYMMDD_HHMMSS.sql`. Перенесите его на целевую машину.

На целевой машине:

```bash
./db_tools.sh restore backups/backup_YYYYMMDD_HHMMSS.sql
```

**Способ 2 — JSON (dumpdata / loaddata)**

На машине-источнике:

```bash
./db_tools.sh export
```

Получится `backups/data_YYYYMMDD_HHMMSS.json`. Перенесите на целевую машину.

На целевой машине:

```bash
./db_tools.sh import backups/data_YYYYMMDD_HHMMSS.json
```

> JSON-экспорт удобен для переноса справочников и небольших объёмов данных. Для больших отчётов с днями лучше использовать SQL-дамп.

### Обновление данных, если внесли изменения в базу на другом ПК

1. Сделайте свежий бэкап на машине, где были изменения:

```bash
./db_tools.sh backup
```

2. Передайте полученный `backups/backup_YYYYMMDD_HHMMSS.sql` на целевую машину.

3. На целевой машине восстановите базу:

```bash
./db_tools.sh restore backups/backup_YYYYMMDD_HHMMSS.sql
```

4. Если изменялась структура моделей, дополнительно примените миграции:

```bash
python manage.py migrate
```

### Docker-вариант

```bash
# Бэкап из запущенного контейнера
sudo docker exec yamoch_db pg_dump -U yamoch_user -d yamoch_remont > backup_db.sql

# Восстановление в остановленный/новый контейнер
# 1. Положить backup_db.sql в корень проекта
# 2. Раскомментировать строку с /docker-entrypoint-initdb.d/ в docker-compose.yml
# 3. Запустить
sudo docker-compose down -v
sudo docker-compose up -d --build
```

## Резервное копирование и восстановление

### Полный архив проекта + дамп БД

```bash
bash make_backup.sh
```

Результат:
- `backup_db.sql` — свежий дамп базы в корне проекта;
- `../backups/codd_backup_YYYYMMDD_HHMMSS.tar.gz` — архив проекта.

### Восстановление из архива

```bash
# 1. Распаковать архив
tar -xzf codd_backup_YYYYMMDD_HHMMSS.tar.gz

# 2. Перейти в папку проекта
cd CODD-m

# 3. Восстановить базу
./db_tools.sh restore backup_db.sql

# 4. При необходимости запустить
python manage.py runserver
# или
sudo docker-compose up -d --build
```

## Работа с Git

Проект ещё не инициализирован как git-репозиторий. Чтобы выложить его на GitHub / GitLab / Bitbucket:

```bash
# 1. Перейти в папку проекта
cd /путь/до/CODD-m

# 2. Инициализировать репозиторий
git init

# 3. Добавить .gitignore (уже есть в проекте) и проверить статус
git status

# 4. Добавить все нужные файлы
git add .

# 5. Сделать первый коммит
git commit -m "Initial commit: CODD-m road repair accounting system"

# 6. Создать удалённый репозиторий на GitHub и связать его
git remote add origin https://github.com/USERNAME/REPO_NAME.git

# 7. Отправить код
git branch -M main
git push -u origin main
```

### Последующие обновления

```bash
git add .
git commit -m "Описание изменений"
git push
```

### Загрузить обновления с сервера

```bash
git pull origin main
```

> Важно: не коммитьте файлы баз данных (`backup_db.sql`, `*.dump`), логи (`*.log`), локальные настройки (`.env`, `local_settings.py`), кэш Python (`__pycache__`, `*.pyc`) и скриншоты. Все они уже исключены в `.gitignore`.

## Переменные окружения

Приложение читает следующие переменные (дефолты указаны для локальной разработки):

| Переменная | Значение по умолчанию | Описание |
|---|---|---|
| `DB_NAME` | `yamoch_remont` | Имя базы данных PostgreSQL |
| `DB_USER` | `yamoch_user` | Пользователь БД |
| `DB_PASSWORD` | `yamoch_pass_2026` | Пароль пользователя БД |
| `DB_HOST` | `localhost` | Хост БД |
| `DB_PORT` | `5432` | Порт БД |
| `DJANGO_SETTINGS_MODULE` | `yamoch_remont.settings` | Модуль настроек Django |
| `SECRET_KEY` | — (захардкожен в `settings.py`) | Секретный ключ Django |

Для production рекомендуется:
- задать `SECRET_KEY` через переменную окружения;
- выключить `DEBUG=False`;
- ограничить `ALLOWED_HOSTS`;
- использовать отдельный файл настроек, например `local_settings.py`.

## Безопасность

- `SECRET_KEY` в `yamoch_remont/settings.py` захардкожен и предназначен только для разработки.
- `DEBUG = True` и `ALLOWED_HOSTS = ['*']` не подходят для production.
- Пароль PostgreSQL в `docker-compose.yml` и `db_tools.sh` открытым текстом — перед production-развёртыванием вынесите их в `.env`.

## Возможные проблемы

**Ошибка подключения к PostgreSQL (`Peer authentication failed`)**

Проверьте, что в `pg_hba.conf` для локальных подключений указан метод `md5` или `password`, либо задайте пароль через переменную окружения `PGPASSWORD`.

**Порт 80 занят в Docker**

В `docker-compose.yml` замените `"0.0.0.0:80:80"` на `"0.0.0.0:8080:80"` и открывайте `http://<IP>:8080`.

**Статика не отдаётся в Docker**

Убедитесь, что в `docker-compose.yml` том `static_files` подключён и к `web`, и к `nginx`, и что `collectstatic` выполнился без ошибок.

## Лицензия

Проект разработан для ГКУ НСО ЦОДД. Внутреннее использование.
