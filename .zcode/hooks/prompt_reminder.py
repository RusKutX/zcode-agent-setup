"""Хук UserPromptSubmit: короткое напоминание протокола запуска задачи из AGENTS.md.

Хук запускается на каждый промпт пользователя и инжектит в диалог одну строку-напоминание.
Битый ввод не должен ронять сессию, поэтому ошибки разбора проглатываются сознательно.
"""
import json
import sys


def main():
    for stream in (sys.stdin, sys.stdout):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except (AttributeError, ValueError):
            pass
    try:
        json.load(sys.stdin)  # событие читаем, содержимое не нужно
    except Exception:
        pass
    reminder = (
        "Протокол запуска задачи (AGENTS.md): 1) назови сложность и путь "
        "(fast/full) одной строкой; 2) средняя и выше - запусти роли: "
        "academic-architect (план), code-explorer (анализ), code-writer "
        "(реализация), code-reviewer (проверка), doc-formatter (документы); "
        "3) вызови навык по типу задачи: feature-dev / code-lab-helper / "
        "theory-research / gost-report-formatter / web-dev."
    )
    output = {
        "hookSpecificOutput": {
            "hookEventName": "UserPromptSubmit",
            "additionalContext": reminder,
        }
    }
    print(json.dumps(output, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
