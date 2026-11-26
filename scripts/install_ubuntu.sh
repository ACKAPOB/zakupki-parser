#!/usr/bin/env bash
set -euo pipefail

# Установка на Ubuntu-сервер: Python-зависимости, Playwright, MariaDB (если нет).

APP_DIR="$(cd "$(dirname "$0")/.." && pwd)"
cd "$APP_DIR"

sudo apt-get update
sudo apt-get install -y python3-venv python3-pip mariadb-server libmariadb-dev

if [ ! -d venv ]; then
  python3 -m venv venv
fi
# shellcheck disable=SC1091
source venv/bin/activate
pip install -U pip
pip install -r requirements.txt
python3 -m playwright install --with-deps chromium

if [ ! -f config.yaml ]; then
  cp config.example.yaml config.yaml
  echo "Создан config.yaml — укажите пароль MariaDB."
fi

echo "Создайте БД, если ещё нет:"
echo "  sudo mysql"
echo "  CREATE DATABASE zakupki CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci;"
echo "  CREATE USER 'zakupki'@'localhost' IDENTIFIED BY 'CHANGE_ME';"
echo "  GRANT ALL ON zakupki.* TO 'zakupki'@'localhost';"
echo "  FLUSH PRIVILEGES;"
echo
echo "Затем:"
echo "  source venv/bin/activate"
echo "  python -m app init-db"
echo "  python -m app worker"
echo "  python -m app web"
