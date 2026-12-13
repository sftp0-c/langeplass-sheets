# Инструкция по развёртыванию

Документ для агента (человека или нейросети), который разворачивает приложение
на сервере. Читать целиком перед началом. Все команды — от пользователя с `sudo`.

**Цель:** приложение доступно по HTTPS-адресу, база сохраняется между
перезапусками, процесс поднимается автоматически после падения и перезагрузки.

---

## 0. Что нужно от владельца сервера

Запросить до начала работ:

| Что | Зачем | Пример |
|---|---|---|
| Домен | Адрес приложения | `sheets.example.ru` (A-запись на IP сервера) |
| SSH-доступ | Установка | пользователь + ключ |
| ОС сервера | Выбор варианта установки | Debian 13 / Ubuntu 24.04 |
| Свободный порт | Прослушивание | 3000 (по умолчанию) |
| Права sudo | Установка пакетов | `sudo -v` должен работать |

**Проверка перед стартом:**

```bash
# 1. Домен указывает на этот сервер?
dig +short sheets.example.ru
curl -s ifconfig.me

# 2. Порт свободен?
ss -tlnp | grep ':3000 ' || echo "порт 3000 свободен"

# 3. Node.js установлен?
node -v
```

Требуется **Node.js 18+**. Если версия ниже — установить:

```bash
curl -fsSL https://deb.nodesource.com/setup_22.x | sudo -E bash -
sudo apt-get install -y nodejs
node -v
```

---

## 1. Размещение файлов

Приложение должно лежать в каталоге, доступном для чтения процессу.

```bash
sudo mkdir -p /opt/sheets
sudo chown "$USER":"$USER" /opt/sheets
git clone <АДРЕС_РЕПОЗИТОРИЯ> /opt/sheets
cd /opt/sheets
npm ci --omit=dev
```

Если репозитория нет — скопировать файлы через `scp`/`rsync`, исключив
`node_modules`, `data.sqlite`, `.env`:

```bash
rsync -av --exclude node_modules --exclude '*.sqlite' --exclude .env \
  ./ user@server:/opt/sheets/
```

**Не копировать чужую `data.sqlite`.** База создастся сама при старте.

---

## 2. Секреты и конфигурация

```bash
cd /opt/sheets
cp .env.example .env
```

Заполнить `.env`:

```bash
# сгенерировать секрет
openssl rand -base64 48
```

```dotenv
JWT_SECRET=<вставить сгенерированную строку>
NODE_ENV=production
PORT=3000
ALLOWED_ORIGINS=https://sheets.example.ru
DB_PATH=/var/lib/sheets/data.sqlite
ADMIN_PASSWORD=<придумать надёжный пароль>
```

Права на файл:

```bash
chmod 600 /opt/sheets/.env
```

Каталог для базы:

```bash
sudo mkdir -p /var/lib/sheets
sudo chown "$USER":"$USER" /var/lib/sheets
```

> **`ALLOWED_ORIGINS`** — точный адрес со схемой, без слэша на конце.
> Если пусто, браузерные запросы с других сайтов блокируются.
> **`ADMIN_PASSWORD`** — пароль создаваемого администратора. Если не задать,
> пароль сгенерируется и один раз появится в логе.

---

## 3. Запуск

Выбрать **один** вариант. Не смешивать.

### Вариант A — systemd (рекомендуется, без лишних зависимостей)

```bash
sudo tee /etc/systemd/system/sheets.service > /dev/null <<'UNIT'
[Unit]
Description=Sheets — план мероприятий
After=network.target

[Service]
Type=simple
User=sheets
WorkingDirectory=/opt/sheets
EnvironmentFile=/opt/sheets/.env
ExecStart=/usr/bin/node /opt/sheets/server.js
Restart=always
RestartSec=3
StandardOutput=journal
StandardError=journal
# изоляция
NoNewPrivileges=true
PrivateTmp=true
ProtectSystem=full
ReadWritePaths=/var/lib/sheets

[Install]
WantedBy=multi-user.target
UNIT
```

Создать пользователя и выдать права:

```bash
sudo useradd --system --no-create-home --shell /usr/sbin/nologin sheets || true
sudo chown -R sheets:sheets /opt/sheets /var/lib/sheets
sudo chmod 600 /opt/sheets/.env
```

> Если каталог принадлежит другому пользователю, поправить `User=` в unit-файле.

Запуск:

```bash
sudo systemctl daemon-reload
sudo systemctl enable --now sheets
sudo systemctl status sheets --no-pager
sudo journalctl -u sheets -n 30 --no-pager
```

### Вариант B — PM2

```bash
sudo npm i -g pm2
cd /opt/sheets
mkdir -p logs
pm2 start ecosystem.config.js
pm2 save
sudo env PATH=$PATH pm2 startup systemd -u "$USER" --hp "$HOME"
```

`ecosystem.config.js` уже настроен на **один процесс** (`instances: 1`) —
это критично, см. раздел «Ограничения».

### Вариант C — Docker

```bash
cd /opt/sheets
docker compose up -d --build
docker compose ps
docker compose logs -n 30
```

Контейнер слушает 3000 внутри сети, наружу не публикуется.
База — в томе `sheets_data`. Проксировать на `127.0.0.1:3000` не получится;
в nginx указать имя контейнера или опубликовать порт только на localhost:

```yaml
ports:
  - "127.0.0.1:3000:3000"
```

---

## 4. Проверка приложения до прокси

```bash
curl -s http://127.0.0.1:3000/health
# ожидается: {"ok":true,...}

curl -s -o /dev/null -w "%{http_code}\n" http://127.0.0.1:3000/
# ожидается: 200
```

Если `health` не отвечает — смотреть логи (п. 3) и раздел «Диагностика».

---

## 5. Reverse proxy и HTTPS (nginx)

```bash
sudo apt-get install -y nginx certbot python3-certbot-nginx
```

Создать конфиг:

```bash
sudo tee /etc/nginx/sites-available/sheets > /dev/null <<'NGINX'
server {
    listen 80;
    server_name sheets.example.ru;

    # ограничение размера тела (импорт CSV, экспорт)
    client_max_body_size 10m;

    location / {
        proxy_pass http://127.0.0.1:3000;
        proxy_http_version 1.1;
        proxy_set_header Host $host;
        proxy_set_header X-Real-IP $remote_addr;
        proxy_set_header X-Forwarded-For $proxy_add_x_forwarded_for;
        proxy_set_header X-Forwarded-Proto $scheme;
        proxy_read_timeout 120s;
    }

    # ── Живое обновление (Server-Sent Events) ──
    # Без этих строк nginx буферизует поток и правки приходят только
    # после перезагрузки страницы.
    location = /api/events {
        proxy_pass http://127.0.0.1:3000;
        proxy_http_version 1.1;
        proxy_set_header Host $host;
        proxy_set_header X-Real-IP $remote_addr;
        proxy_set_header X-Forwarded-For $proxy_add_x_forwarded_for;
        proxy_set_header X-Forwarded-Proto $scheme;

        proxy_buffering off;
        proxy_cache off;
        gzip off;
        add_header X-Accel-Buffering no;

        # соединение долгоживущее — не рвать по таймауту
        proxy_read_timeout 24h;
        proxy_send_timeout 24h;
        chunked_transfer_encoding on;
    }
}
NGINX
```

Включить и получить сертификат:

```bash
sudo ln -sf /etc/nginx/sites-available/sheets /etc/nginx/sites-enabled/sheets
sudo nginx -t
sudo systemctl reload nginx
sudo certbot --nginx -d sheets.example.ru --redirect
```

Проверить:

```bash
curl -sI https://sheets.example.ru/health
# ожидается: HTTP/2 200
```

> **Важно:** заголовки `X-Forwarded-*` обязательны. Приложение включает
> `trust proxy`, чтобы определять IP клиента для лимита попыток входа.

---

## 6. Первый вход

1. Открыть `https://sheets.example.ru`
2. «Войти для редактирования»
3. Логин `admin`, пароль из `ADMIN_PASSWORD` (или из лога при старте)
4. **Сразу сменить пароль**: «Пользователи» → строка `admin` → поле «новый пароль» → ↻
5. Создать рабочие учётные записи с нужными ролями

Роли:

| Роль | Просмотр | Редактирование | Управление доступами |
|---|---|---|---|
| Администратор | да | да | да |
| Редактор | да | да | нет |
| Только чтение | да | нет | нет |

---

## 7. Резервное копирование

База — один файл. Копировать ежедневно:

```bash
sudo mkdir -p /var/backups/sheets
sudo tee /etc/cron.daily/sheets-backup > /dev/null <<'CRON'
#!/bin/sh
set -e
mkdir -p /var/backups/sheets
cp /var/lib/sheets/data.sqlite "/var/backups/sheets/data-$(date +%F).sqlite"
find /var/backups/sheets -name 'data-*.sqlite' -mtime +30 -delete
CRON
sudo chmod +x /etc/cron.daily/sheets-backup
```

Проверить: `sudo /etc/cron.daily/sheets-backup && ls -la /var/backups/sheets`

Восстановление: остановить сервис, положить файл на место, запустить.

```bash
sudo systemctl stop sheets
sudo cp /var/backups/sheets/data-2026-12-13.sqlite /var/lib/sheets/data.sqlite
sudo chown sheets:sheets /var/lib/sheets/data.sqlite
sudo systemctl start sheets
```

---

## 8. Диагностика

| Симптом | Причина | Решение |
|---|---|---|
| `ОШИБКА: не задан JWT_SECRET` | нет переменной | заполнить `.env` |
| Сервис падает сразу | синтаксис/порт занят | `journalctl -u sheets -n 50` |
| 502 от nginx | приложение не слушает | `ss -tlnp \| grep 3000` |
| Белая страница | статика не отдаётся | проверить `WorkingDirectory` |
| «Неверные данные» при верном пароле | блокировка после 10 попыток | подождать 15 мин или сменить IP |
| Данные откатились сами | два процесса на одной базе | оставить один, см. ниже |
| `SQLITE_CONSTRAINT` в логе | пустой `sheet_id` | проверить DB_PATH |

Проверка занятости порта и лишних процессов:

```bash
ss -tlnp | grep 3000
pgrep -af 'node.*server.js'   # должен быть ровно один
```

---

## 9. Обновление

```bash
cd /opt/sheets
sudo systemctl stop sheets          # или: pm2 stop sheets / docker compose down
git pull
npm ci --omit=dev
sudo systemctl start sheets
curl -s http://127.0.0.1:3000/health
```

Перед обновлением **сделать резервную копию базы** (п. 7).

---

## 10. Ограничения — прочитать обязательно

1. **Один процесс на базу.** `sql.js` держит базу в памяти и при каждом
   изменении перезаписывает файл целиком. Два процесса затрут данные друг
   друга. Не запускать PM2 в `cluster`, не ставить `instances > 1`,
   не запускать systemd и Docker одновременно.

2. **Нагрузка.** Рассчитано на 10–50 человек с одним документом.
   Не рассчитано на сотни одновременных редакторов.

3. **Память.** База целиком в RAM. Файл 60 КБ — норма. При росте до сотен
   мегабайт вырастет и потребление памяти.

4. **Атомарная запись.** База пишется через временный файл и `rename`,
   поэтому обрыв питания не рвёт файл. Но одновременная работа двух процессов
   по-прежнему ломает данные.

5. **HTTPS обязателен.** Без него логины и пароли идут открытым текстом.

6. **`JWT_SECRET` нельзя менять на лету** — все пользователи выйдут из системы.
   Это нормально при компрометации секрета.

---

## 11. Чек-лист приёмки

Отметить каждый пункт:

- [ ] `curl /health` возвращает `{"ok":true}`
- [ ] HTTPS открывается без предупреждений браузера
- [ ] Вход под `admin` работает
- [ ] Пароль `admin` сменён с дефолтного
- [ ] Создана хотя бы одна рабочая учётка
- [ ] Правка ячейки сохраняется после `Ctrl+F5`
- [ ] Экспорт Excel скачивается и открывается в Excel
- [ ] История показывает изменение и откатывает его
- [ ] `pgrep -af 'node.*server.js'` — ровно один процесс
- [ ] Перезагрузка сервера (`sudo reboot`) — приложение поднялось само
- [ ] Резервная копия базы создаётся по cron
- [ ] `/var/lib/sheets/data.sqlite` существует и принадлежит сервисному пользователю

---

## 12. Откат развёртывания

```bash
sudo systemctl disable --now sheets
sudo rm /etc/systemd/system/sheets.service
sudo rm /etc/nginx/sites-enabled/sheets
sudo systemctl reload nginx
```

Файлы в `/opt/sheets` и база в `/var/lib/sheets` остаются — удалить вручную
после подтверждения владельцем.
