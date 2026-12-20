# Сборка отчёта и тезисов

Текст пишется в Markdown, Word-файл собирается скриптами на стандартной библиотеке Python, без LibreOffice и pandoc.

| Файл | Назначение |
|---|---|
| `vkr-report.draft.md` | Черновик отчёта: ссылки на источники записаны ключами `[@key]` |
| `refs.json` | Библиографические записи по ГОСТ Р 7.0.100, ключ → запись |
| `cite.py` | Нумерует источники в порядке первого упоминания и подставляет список вместо `[[REFS]]` |
| `md2docx.py` | Markdown → `.docx` по правилам оформления ИТМО (профиль `vkr`) или тезисов КМУ (профиль `thesis`) |
| `title.json` | Титульный лист отчёта |
| `pdftext.swift`, `tocpages.py` | Номера страниц для содержания по готовому PDF |
| `toc-pages.json` | Номера страниц содержания, найденные последним прогоном |

## Отчёт

```bash
python3 -I src/docs/cite.py src/docs/vkr-report.draft.md src/docs/refs.json docs/results/vkr-report.md
python3 -I src/docs/md2docx.py vkr docs/results/vkr-report.md docs/results/vkr-report.docx src/docs/title.json
```

Без пятого аргумента в содержании стоят заглушки `@@01`, `@@02`… После загрузки в Google Docs и выгрузки PDF номера страниц находятся так:

```bash
swift src/docs/pdftext.swift report.pdf pages.json
python3 -I src/docs/tocpages.py docs/results/vkr-report.md pages.json src/docs/toc-pages.json
python3 -I src/docs/md2docx.py vkr docs/results/vkr-report.md docs/results/vkr-report.docx src/docs/title.json src/docs/toc-pages.json
```

Содержание в Word собрано как поле TOC: при открытии Word предлагает обновить поля и пересчитывает страницы под свою вёрстку.

## Тезисы

```bash
python3 -I src/docs/md2docx.py thesis docs/results/s7-theses.md docs/results/s7-theses.docx
```

## Разметка

- `# 1 Раздел` — заголовок раздела с новой страницы, `# ВВЕДЕНИЕ` — структурный элемент по центру, `##` — подраздел.
- `Таблица 1.1 – Название` и следом таблица с вертикальными чертами — таблица с подписью; ширина столбцов считается по содержимому.
- `![Рисунок 1.1 – Название](../../assets/x.png)` — рисунок по центру с подписью под ним.
- `- пункт` превращается в «– пункт», `1. пункт` в «1) пункт»; в списке источников нумерация остаётся «1.».
