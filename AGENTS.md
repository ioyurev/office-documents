# Инструментарий офисных документов (`office-documents`)

1. **Назначение и стек:** детерминированная инспекция и редактирование офисных документов на уровне XML/архивов (`Python >= 3.11`, `lxml`, менеджер `uv`).
2. **Команды запуска и проверок:** прогон тестов `uv run --directory .agents/skills/office-documents pytest -q`; полный статический контроль `uv run --directory .agents/skills/office-documents ruff check scripts tests` и `uv run --directory .agents/skills/office-documents/scripts mypy .` (плюс `.pre-commit-config.yaml` при коммите в скилле).
3. **Архитектурные границы:** разбор манифестов, маркапа, таблиц, стилей, медиа и инспекция XML изолированы в чистом пакете `scripts/docx_lib/` (`Functional Core`), а файловый I/O и атомарная перепаковка ZIP-архивов сосредоточены на границе `archive.py` / `docx_patch.py`.
4. **Ограничения и ловушки OOXML:** всегда проверять отсутствие lock-файла Word (`~$...`); не разрушать узлы `<m:oMath>`, `<w:object>` и `<w:drawing>`; множественные `insert_after` на один якорь применяются в порядке LIFO; перед `replace_substring` сверять сегменты текста через `--inspect`.
