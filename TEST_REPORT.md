# TEST REPORT

Smoke-test выполнен через FastAPI TestClient.

## Результаты

- health | 200
- create_project | 1
- save_glossary | 200
- draft_segments | 1
- save_segments | 200
- qa_score | 96
- export_txt | 200 | 324
- export_html | 200 | 2189
- export_json | 200 | 2249
- export_docx | 200 | 37180
- upload_txt | 200 | Hello project

Все ключевые сценарии прошли: health-check, создание проекта, сохранение глоссария, построение черновика, сохранение правок, QA, экспорт и загрузка TXT.