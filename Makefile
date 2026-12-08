# Makefile для управления проектом prognoz_pogod.py
SHELL := /usr/bin/env bash
.DEFAULT_GOAL := help

SCRIPT := prognoz_pogod.py
VENV := .venv
UV := uv
PACKAGES := matplotlib pandas requests openpyxl

# Выходные артефакты программы
EXCEL_OUT := prognoz_pogod_3days.xlsx
CHART_OUT := prognoz_pogod_3days.png
LOG_OUT := prognoz_pogod.log

.PHONY: help uv-check init install chmod setup run run-default clean distclean reset

help: ## Показать справку по доступным командам
	@echo "Доступные команды управления проектом:"
	@grep -E '^[a-zA-Z_-]+:.*?## .*$$' $(MAKEFILE_LIST) | awk 'BEGIN {FS = ":.*?## "}; {printf "  \033[36m%-14s\033[0m %s\n", $$1, $$2}'

uv-check: ## Проверить наличие uv и установить при необходимости
	@if ! command -v $(UV) >/dev/null 2>&1; then \
		echo "uv не найден. Устанавливаем uv..."; \
		curl -LsSf https://astral.sh/uv/install.sh | sh; \
	else \
		echo "uv установлен: $$($(UV) --version)"; \
	fi

init: uv-check ## Инициализировать проект и виртуальное окружение .venv
	@if [ ! -f "pyproject.toml" ]; then \
		$(UV) init --no-workspace --no-readme --app; \
		rm -f main.py hello.py; \
	fi
	@if [ ! -d "$(VENV)" ]; then \
		$(UV) venv; \
	fi

install: init ## Установить все необходимые библиотеки через uv
	$(UV) add $(PACKAGES)

chmod: ## Выдать права на выполнение главному скрипту
	@if [ -f "$(SCRIPT)" ]; then \
		chmod +x $(SCRIPT); \
		echo "Права +x выданы для $(SCRIPT)"; \
	else \
		echo "Файл $(SCRIPT) не найден!"; exit 1; \
	fi

setup: install chmod ## Полная настройка проекта (окружение + библиотеки + права)
	@echo "Настройка проекта завершена. Для запуска выполните: make run"

run: ## Запустить программу в интерактивном режиме (с вводом города)
	$(UV) run $(SCRIPT)

run-default: ## Запустить программу с местом по умолчанию (д. Докша)
	printf "\n" | $(UV) run $(SCRIPT)

clean: ## Удалить временные файлы, логи, кэш и сгенерированные отчеты
	rm -f $(EXCEL_OUT) $(CHART_OUT) $(LOG_OUT)
	rm -rf __pycache__ .pytest_cache .ruff_cache
	find . -type f -name "*.py[co]" -delete
	@echo "Временные файлы и результаты работы очищены."

distclean: clean ## Полная очистка (включая виртуальное окружение .venv и uv.lock)
	rm -rf $(VENV) uv.lock pyproject.toml .python-version
	@echo "Виртуальное окружение и файлы конфигурации uv удалены."

reset: distclean setup ## Полный сброс и переустановка проекта с нуля
