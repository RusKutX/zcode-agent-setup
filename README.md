# zcode-agent-setup

Инфраструктура агента ZCode для учебного проекта C:\ZCode: правила, навыки, субагенты, хуки и конфигурация MCP. Репозиторий - бэкап и способ перенести настройку на другую машину.

## Структура

- `AGENTS.md` - правила работы агента: протокол запуска задачи (оценка сложности, роли, навыки, маршрутизация MCP), стандарты кода, оформление документов по ГОСТ 7.32-2017, гигиена метаданных сдаваемых работ.
- `.zcode/config.json` - MCP-серверы (sqlite, playwright, clangd) и хуки: напоминание протокола на каждый промпт (UserPromptSubmit) и журнал запусков субагентов и навыков (PostToolUse, Agent|Skill) в .tasks/agent-log.md.
- `.zcode/agents/` - пять ролей: academic-architect, code-explorer, code-writer, code-reviewer, doc-formatter.
- `.zcode/skills/` - пять навыков: feature-dev, code-lab-helper, theory-research, web-dev, gost-report-formatter (со скриптами сборки отчета и чистки метаданных документов).
- `.zcode/hooks/` - скрипты хуков: prompt_reminder.py, log_tool_use.py.
- `.zcode/docs/audit/` - находки и план перестройки инфраструктуры от 09.12.2026.

## Синхронизация

Сам `C:\ZCode` - git-репозиторий с этим удаленным репозиторием: правки инфраструктуры синхронизируются `git add -A && git commit -m "..." && git push` без промптов. `.tasks\`, `.playwright-mcp\` и персональные файлы исключены через `.gitignore`. Токен - в Credential Manager (git:https://github.com). Аналогичная схема у `C:\ZCodePCHelper` → `RusKutX/zcode-pchelper-setup`.

## Перенос на машину

1. Скопировать `AGENTS.md` в корень проекта, каталог `.zcode` - рядом с ним.
2. Проверить пути в `.zcode/config.json` и в описаниях навыков: uv, Node.js, clangd и pandoc на этой машине лежат вне PATH, абсолютные пути указаны в AGENTS.md.
3. Хуки включены ключом `hooks.enabled: true`; скрипты хуков запускаются через uv (--no-project --python 3.12).
4. `clean_doc_metadata.py` требует pywin32: `uv run --python 3.12 --with pywin32 ...`.

Особенности: субагентов visual-judge плагинов documents/pdf/presentations/spreadsheets не запускать - привязка модели падает с provider-not-found; правка ключа "agents" в манифестах плагинов не переживает их обновление, при возврате агента правку повторяют.

Состояние: 09.12.2026, ZCode с GLM-5.3-Flash (Z.ai), Windows.
