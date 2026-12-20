# Инструментарий офисных документов (`office-documents`)

1. **Назначение и стек:** детерминированная инспекция и редактирование офисных документов на уровне XML/архивов (`Python >= 3.11`, `lxml`, менеджер `uv`).
2. **Команды запуска и проверок:** прогон тестов `uv run --directory .agents/skills/office-documents pytest -q`; полный статический контроль `uv run --directory .agents/skills/office-documents ruff check scripts tests` и `uv run --directory .agents/skills/office-documents/scripts mypy .` (плюс `.pre-commit-config.yaml` при коммите в скилле).
3. **Архитектурные границы:** разбор манифестов, маркапа, таблиц, стилей, медиа и инспекция XML изолированы в чистом пакете `scripts/docx_lib/` (`Functional Core`), а файловый I/O и атомарная перепаковка ZIP-архивов сосредоточены на границе `archive.py` / `docx_patch.py`.
4. **Ограничения и ловушки OOXML:** всегда проверять отсутствие lock-файла Word (`~$...`); не разрушать узлы `<m:oMath>`, `<w:object>` и `<w:drawing>`; множественные `insert_after` на один якорь применяются в порядке LIFO; перед `replace_substring` сверять сегменты текста через `--inspect`.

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

<!-- TODO: расширение office-documents на табличные, презентационные и ODF-форматы
(.xlsx, .pptx, .odt, .ods, .odp). Требуемый результат: общая абстракция
архивно-XML операций (ZIP-контейнер, инспекция, очистка осиротевших медиа, атомарная
перепаковка) и разделение форматно-специфичных пакетов в scripts/; инспекция и
детерминированный патчинг .xlsx (листы, ячейки, формулы, стили) и .pptx (слайды,
текстовые блоки, таблицы, медиа, заметки); поддержка OpenDocument (.odt, .ods, .odp
поверх content.xml, styles.xml, META-INF/manifest.xml) с очисткой неиспользуемых
Pictures/*; обновление SKILL.md, AGENTS.md и тестов под строгим профилем pre-commit
(ruff ALL, mypy strict, vulture). Границы: без визуального рендеринга через
LibreOffice/pdftoppm без отдельного согласования; предметная редактура остаётся в
scientific-writing. Приоритет: средний, после стабилизации .docx-ядра. Критерий
завершения: поддержка реализована в пакете, покрыта тестами, пройдены pre-commit и
валидация скилла; связанные материалы: SKILL.md, AGENTS.md, pyproject.toml,
scripts/docx_patch.py. -->
