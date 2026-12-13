# Typst Office

Сборка редактируемых DOCX, ODT и PPTX из исходников Typst.
Программа создаёт эталонный PDF, проверяет структуру записки и сравнивает результат после экспорта из LibreOffice или Microsoft Office для macOS.

[Документация](https://kirill555dg.github.io/typst-office/) · [Сборка и проверки](docs/native.md) · [Пример сравнения](https://kirill555dg.github.io/typst-office/demo/)

```sh
uv tool install git+https://github.com/Kirill555dg/typst-office.git@v0.5.0
typst-office build main.typ docx out/word --root . --form-pages 2
typst-office build main.typ odt out/writer --root . --form-pages 2
typst-office build slides.typ pptx out/slides --root .
typst-office check-docx out/word/export.docx
typst-office check-metadata out/word/export.docx --reference out/word/reference.pdf
```

В примере для записки первые два листа — титул и задание.
Для документа без бланков уберите `--form-pages 2`.
[Цельные бланки](docs/native.md#forms) и сканы можно сохранить отдельными листами с помощью `--form-mode fixed`.
[Продолжения таблиц](docs/native.md#tables) проверяются по фактической разбивке в каждом редакторе.
Для проверки без автоматических переносов укажите `--no-auto-table-breaks`.
Нужны Python от 3.11, Typst (проверен 0.14.2), шрифты проекта и LibreOffice для стандартной проверки.
Используйте только доверенные исходники.

DOCX содержит абзацы, стили, заголовки, простые таблицы и формулы Office Math.
Профиль рассчитан на книжный A4 и примеры [ГОСТ 7.32](https://github.com/Kirill555dg/typst-gost-7-32).
Сложные объекты, бланки, исходные номера и полноту нужно проверять отдельно.
Примеры [презентаций](https://github.com/Kirill555dg/typst-defense-slides) экспортируются в текстовые блоки с графическим фоном.
Автоматические проверки не дают заключения нормоконтролёра.

[Проверка свойств и языков](docs/native.md#metadata) сверяет готовый файл с эталонным PDF.
Опция [`--restore-metadata`](docs/native.md#restore) сохраняет исправленные свойства в отдельной копии PDF редактора.

## Разработка

```sh
uv sync --locked
uv run python -m unittest discover -s tests
uv run typst-office build examples/record.typ docx sample-word
uv run typst-office build examples/talk.typ pptx sample-deck
uv run typst-office diff docs/_files/before.pdf docs/_files/after.pdf review
```

Последняя команда намеренно показывает различие и возвращает 1.
HTML открывается из `review/index.html`.
Файлы проверок могут содержать все данные исходника.
В GitHub Actions выполняется сборка учебных примеров через LibreOffice, документация Diplodoc публикуется на GitHub Pages.

[Лицензия MIT](LICENSE)
