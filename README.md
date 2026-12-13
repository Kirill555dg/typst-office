# PDF Proof

Локальный инструмент сравнения версий PDF и подготовки копий Word, Writer и PowerPoint. Работает с PDF из любого редактора. Исходные файлы и эталоны не перезаписывает.

[Документация](https://kirill555dg.github.io/pdf-proof/) · [Сравнение в браузере](https://kirill555dg.github.io/pdf-proof/demo/) · [Проверка в Git](docs/review.md) · [Экспорт](docs/office.md)

```sh
uv tool install git+https://github.com/Kirill555dg/pdf-proof.git@v0.2.0
pdf-proof diff before.pdf after.pdf review
pdf-proof export report.pdf report.docx --mode editable
pdf-proof export slides.pdf slides.pptx --mode faithful
pdf-proof roundtrip report.pdf odt proof
```

Первая команда устанавливает приложение. Для разработки в клоне используйте `uv sync --locked` и `uv run pdf-proof`. Проверки запускаются командой `uv run python -m unittest discover -s tests`. Требуется Python 3.11 или новее. Тестовые PDF для демонстрации получены из [примера с разными интервалами](https://github.com/Kirill555dg/typst-gost-7-32/blob/main/examples/profiles/window.typ). Документация собирается через Diplodoc и публикуется при обновлении docs в main или ручном запуске workflow.

Открывайте `review/index.html` локально. Код выхода сравнения — 0 при совпадении, 1 при отличиях, 2 при ошибке. Проверяйте отдельно содержимое и ссылки, поскольку сравниваются пиксели и размеры листов. Результат Office зависит от исходного PDF, шрифтов и редактора. Сохраняйте редактируемый оригинал.

[MIT](LICENSE) · [Отчёты Typst](https://github.com/Kirill555dg/typst-gost-7-32) · [Презентации Touying](https://github.com/Kirill555dg/typst-defense-slides)

[Как проверить обратную сборку](docs/roundtrip.md) через LibreOffice с нулевым порогом и отдельной проверкой размера бумаги.
