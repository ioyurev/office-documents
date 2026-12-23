# Инструментарий офисных документов (`office-documents`)

1. **Назначение и стек:** детерминированная инспекция и lossless-редактирование офисных документов `.docx`, `.xlsx`, `.pptx` на уровне XML/архивов (`Python >= 3.11`, `lxml`, менеджер `uv`, опционально LibreOffice `soffice.com` для пересчёта `.xlsx`).
2. **Команды запуска и проверок:** прогон тестов `uv run --directory .agents/skills/office-documents pytest -q`; полный статический контроль `uv run --directory .agents/skills/office-documents ruff check scripts tests` и `uv run --directory .agents/skills/office-documents/scripts mypy .` (плюс `.pre-commit-config.yaml` при коммите в скилле).
3. **Архитектурные границы:** общие ZIP/lock/XML-примитивы вынесены в `scripts/ooxml_common/`, форматная логика (`Functional Core`) изолирована в `scripts/{docx_lib,xlsx_lib,pptx_lib}/`, а файловый I/O, атомарная перепаковка и CLI сосредоточены на границе `archive.py` и `scripts/{docx_patch,xlsx_patch,pptx_patch}.py`.
4. **Ограничения и ловушки OOXML:** проверять отсутствие lock-файла Office (`~$...`); в `.docx` не разрушать `<m:oMath>`, `<w:object>` и `<w:drawing>`, `insert_after` на один якорь идут в порядке LIFO; в `.xlsx` не сохранять шаблоны через `openpyxl` (удаляет `x14:dataValidations` и `printerSettings*.bin`), а при пересчёте через LibreOffice сбрасывать кэш `<v>`/`t` на копии, запускать на Windows `soffice.com` (не `soffice.exe`) с `CREATE_NO_WINDOW` и возвращать в архив только `<v>`/`t`.

<!-- TODO: расширение возможностей редактирования .docx (office-documents). Назначение:
опциональная поддержка Track Changes (<w:ins>, <w:del> с w:author и w:date) с
сохранением защиты <m:oMath>, <w:object> и <w:drawing>; 4-файловая связка
современных комментариев Word (comments.xml, commentsExtended.xml, commentsIds.xml,
commentsExtensible.xml) и ответы на существующие комментарии; опциональная адресация
абзацев по w14:paraId в MatchRule; опциональная XSD-валидация OOXML перед записью.
Основание: сравнение открытых решений (anthropics/skills, minimax-docx,
knorq-ai/docx-mcp-server); сохраняется стек Python >= 3.11 + lxml. Границы: без
генерации документов с нуля, без .NET/Node.js; защита math/drawing-узлов и очистка
word/media/* обязательны. Приоритет: средний. Критерий завершения: реализовано в
scripts/docx_lib/, покрыто тестами, пройдены pre-commit и валидация скилла; связанные
материалы: SKILL.md, AGENTS.md, scripts/docx_lib/models.py, patcher_ops.py,
text_ops.py. -->

<!-- TODO: расширение office-documents на ODF-форматы (.odt, .ods, .odp). Требуемый
результат: поддержка OpenDocument (инспекция и детерминированный патчинг поверх
content.xml, styles.xml, META-INF/manifest.xml) с очисткой неиспользуемых
Pictures/* и интеграцией в общие архивно-XML примитивы `scripts/ooxml_common/`;
обновление SKILL.md, AGENTS.md, references/ и тестов под строгим профилем pre-commit
(ruff ALL, mypy strict, vulture, deptry). Границы: без визуального рендеринга через
LibreOffice/pdftoppm без отдельного согласования; предметная редактура остаётся в
scientific-writing. Приоритет: средний. Критерий завершения: поддержка ODF
реализована в пакете, покрыта тестами, пройдены pre-commit и валидация скилла;
связанные материалы: SKILL.md, AGENTS.md, pyproject.toml, scripts/ooxml_common/. -->
