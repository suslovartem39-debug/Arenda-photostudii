# Фотостудия «Кадр» — команды управления
# Запуск: make setup / make run / make test

.PHONY: setup run test clean

PY ?= python

setup:            ## окружение, зависимости, .env, БД
	$(PY) -m venv .venv
	$(PY) -m pip install -r requirements.txt
	$(PY) create_db.py

run:              ## запустить приложение
	$(PY) app.py

test:             ## прогнать тесты
	$(PY) -m pytest

clean:            ## удалить базу и кэши
	rm -f Фотостудия.mdb schema_report.txt
	rm -rf __pycache__ .pytest_cache
