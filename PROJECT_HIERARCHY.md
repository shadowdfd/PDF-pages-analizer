# Иерархия файлов проекта

## Структура исходников

```text
pdfpages_pro.py             основное приложение
config_editor.py            редактор настроек; импортируется из основного приложения при открытии
setting.py                  общие константы и имя config.yaml
config.yaml                 пользовательские настройки и форматы
modules/
├── __init__.py
├── defaults.py             значения настроек и форматов по умолчанию
├── treeview_tab.py         таблица/дерево интерфейса
├── print_calculation.py    проверка и формулы расчёта печати
├── print_calculation_tab.py вкладка расчёта и экспорт TXT/PDF
├── print_report_pdf.py     форматирование PDF-отчёта
├── print_settings.py       настройки устройств, материалов и YAML
├── highscores.py           чтение и сохранение рекордов игр
├── arkanoid_game.py        отдельный игровой модуль
├── galaga_game.py          отдельный игровой модуль
├── snake_game.py           отдельный игровой модуль
└── tetris_game.py          отдельный игровой модуль
tests/
├── test_*.py               тестовые и отладочные скрипты
└── *_debug.log             отладочный лог теста
img/                        иконки и изображения
```

## Цепочка основного приложения

```text
pdfpages_pro.py
├── setting.py
├── modules/defaults.py
├── modules/treeview_tab.py
├── config.yaml
├── img/*.png, img/logo.png
└── config_editor.py         загружается только при открытии редактора
    ├── setting.py
    ├── modules/defaults.py
    ├── config.yaml
    └── img/icon_conf.png
```

`modules/` — Python-пакет. Импорты из приложения и тестов используют полные пути `modules.<имя_модуля>`. Игровые модули запускаются из основного приложения и используют `modules.highscores`.

## Ресурсы и сборка

Основное приложение загружает PNG-иконки из `img/`, а логотип — при открытии окна «О программе». Спецификации `pdfpages_pro.spec` и `config.spec` включают каталог `img`. Основная спецификация явно включает редактор и игры как hidden imports, поскольку они загружаются динамически.

PDF выбирает пользователь; приложение создаёт Excel-отчёты `.xlsx` и текстовые отчёты `.txt`. Эти файлы не являются Python-модулями проекта.

В корне также находятся `requirements.txt`, документация, `file_version_info.txt`, `Installer/`, `PDF/`, `.github/`, `.vscode/`, а также генерируемые `build/`, `dist/`, `.venv/` и `__pycache__/`.
