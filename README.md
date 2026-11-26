# Сбор закупок ЕИС 2.0

Фоновый сервис для Ubuntu: непрерывно собирает закупки и планы-графики с zakupki.gov.ru **без API**, теми же приёмами, что уже работали в старом парсере (браузер Playwright для планов, HTTP с паузами и сменой User-Agent для поиска). Данные пишутся в **MariaDB** сразу после получения, с датой/временем и историей статусов.

Старые скрипты (`parser_extended.py`, `plans_parser/`, `run_all.py`) оставлены как эталон обхода защиты.

## Что умеет

- Работает постоянно, а не одним ночным прогоном
- Хранит закупки, лоты, планы, позиции, **все смены статуса** (дата и время)
- Хранит **последнюю ошибку** и время ошибки
- Просроченные/ошибочные позиции поднимает **вне очереди**, но не чаще чем раз в час (настраивается)
- Имитирует человека: случайные паузы, cooldown при WAF/шлюзе ЕИС, пауза при серии ошибок
- Раз в сутки выгружает XLSX и/или CSV; опционально письмо
- CLI для ручного сбора и веб-интерфейс (просмотр, очередь, выгрузка)
- Заготовка экрана «Отчёт» — форму можно подключить позже

## Установка на Ubuntu

```bash
cd /opt
# скопируйте проект в /opt/zakupki-parser
cd /opt/zakupki-parser
bash scripts/install_ubuntu.sh
```

Создайте базу и пользователя MariaDB, пропишите URL в `config.yaml`, затем:

```bash
source venv/bin/activate
python -m app init-db
sudo cp systemd/zakupki-worker.service /etc/systemd/system/
sudo cp systemd/zakupki-web.service /etc/systemd/system/
# поправьте User и WorkingDirectory в unit-файлах
sudo systemctl daemon-reload
sudo systemctl enable --now zakupki-worker zakupki-web
```

Веб-интерфейс: `http://сервер:8080`

## Команды

```bash
python -m app init-db
python -m app seed
python -m app worker
python -m app web --host 0.0.0.0 --port 8080
python -m app fetch                         # все ИНН из БД, сразу
python -m app fetch -i 2312054894 --kind purchases
python -m app fetch --enqueue               # только в очередь воркера
python -m app fetch-one --purchase 0373200...
python -m app fetch-one --plan 2026037...
python -m app export --format xlsx
python -m app status
```

Список организаций: `inn_list.txt` (`ИНН|Название`).

## Повторы при ошибках

Если позицию не удалось получить, ошибка сохраняется. Если успех был больше `stale_after_hours` назад (по умолчанию 48 ч) или его не было вовсе, задача получает высокий приоритет. Следующая попытка — через `retry_interval_seconds` (по умолчанию 1 час) с небольшим разбросом. Между попытками воркер продолжает другие закупки.

## Конфиг

См. `config.example.yaml`. Важные поля:

- `worker.delay_*` — паузы как у человека
- `worker.waf_cooldown_seconds` — пауза при 403/503/шлюзе (как в старом коде, 60 с)
- `export.daily_hour` / `daily_minute` — ночная выгрузка
- `export.email_enabled` — отправка файлов на почту
