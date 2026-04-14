# Ассистент переводчика — product MVP

Полноценное web-приложение для переводчика с серверной частью.

## Что уже работает

- web-интерфейс в браузере;
- backend на FastAPI;
- база SQLite;
- создание и хранение проектов;
- загрузка TXT, DOCX, PDF;
- сегментация текста;
- черновой перевод в двух режимах:
  - `Rule-based` — работает без внешнего API;
  - `OpenAI-compatible API` — реальный вызов LLM через backend;
- редактирование по сегментам;
- глоссарий проекта;
- память переводов на основе внесённых правок;
- QA-проверки и риск-сегменты;
- экспорт в TXT, HTML, JSON, DOCX.

## Структура проекта

- `app.py` — backend и API
- `static/index.html` — интерфейс
- `static/styles.css` — стили
- `static/app.js` — клиентская логика
- `data/app.db` — SQLite база
- `Dockerfile` — контейнеризация
- `render.yaml` — пример деплоя на Render
- `TEST_REPORT.md` — результат smoke-test

## Локальный запуск

```bash
pip install -r requirements.txt
uvicorn app:app --reload --host 127.0.0.1 --port 8000
```

После запуска откройте:

```text
http://127.0.0.1:8000
```

## Запуск в Docker

```bash
docker build -t translator-assistant .
docker run -p 8000:8000 translator-assistant
```

## Облачный запуск без установки Python на свой компьютер

Самый простой путь — Render:

1. Загрузите проект в GitHub.
2. Создайте новый Web Service в Render.
3. Подключите репозиторий.
4. Render увидит `Dockerfile` и `render.yaml`.
5. После деплоя приложение откроется в браузере как обычный сайт.

## Важное ограничение

`Rule-based` режим работает сразу и подходит для офлайн-демонстрации.

Для **реального LLM-перевода** нужен внешний API-ключ и совместимый endpoint `/chat/completions`.
