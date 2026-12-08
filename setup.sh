#!/usr/bin/env bash
set -euo pipefail

SCRIPT_NAME="prognoz_pogod.py"

echo "=== 1. Проверка наличия менеджера пакетов uv ==="
if ! command -v uv &> /dev/null; then
    echo "uv не найден. Устанавливаем uv..."
    curl -LsSf https://astral.sh | sh
    export PATH="$HOME/.local/bin:$PATH"
else
    echo "uv уже установлен: $(uv --version)"
fi

echo "=== 2. Инициализация проекта и виртуального окружения ==="
if [ ! -f "pyproject.toml" ]; then
    uv init --no-workspace --no-readme --app
    rm -f main.py hello.py
fi

if [ ! -d ".venv" ]; then
    uv venv
fi

echo "=== 3. Установка необходимых библиотек ==="
uv add matplotlib pandas requests openpyxl

echo "=== 4. Настройка прав на выполнение ==="
if [ -f "$SCRIPT_NAME" ]; then
    chmod +x "$SCRIPT_NAME"
    echo "Права +x успешно выданы для $SCRIPT_NAME"
else
    echo "Внимание: файл $SCRIPT_NAME не найден в текущей директории."
fi

echo "=== Готово! ==="
echo "Для запуска программы используйте команду:"
echo "  uv run $SCRIPT_NAME"