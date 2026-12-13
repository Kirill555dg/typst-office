# Сравнение PDF и экспорт в Office

[Открыть интерактивный пример](https://kirill555dg.github.io/pdf-proof/demo/). В одном и том же документе интервал заголовка изменился с полуторного на одинарный. Можно передвинуть границу или подсветить отличия.

{% list tabs %}

- Установка

  ```sh
  uv tool install git+https://github.com/Kirill555dg/pdf-proof.git@v0.2.0
  pdf-proof --help
  ```

  Нужны [uv](https://docs.astral.sh/uv/) и Python от версии 3.11. При запуске обработка документов идёт локально.

- Сравнение

  Скачайте [исходный PDF](_files/before.pdf) и [изменённый PDF](_files/after.pdf).

  ```sh
  pdf-proof diff before.pdf after.pdf review
  ```

  Откройте `review/index.html`. Код выхода 1 означает найденное визуальное изменение. [Как читать отчёт](diff.md).

- Экспорт

  ```sh
  pdf-proof export report.pdf report.docx --mode editable
  pdf-proof export slides.pdf slides.pptx --mode faithful
  pdf-proof roundtrip report.pdf odt proof
  ```

  При выгрузке слайдов в режиме faithful каждая страница будет одним изображением. [Как выбрать режим](office.md).

{% endlist %}

{% note warning "Перед передачей отчёта сравнения" %}

HTML-отчёт содержит страницы обоих документов. Не публикуйте его, если в них есть персональные или закрытые сведения. Проверяйте, не появились ли новые данные под графикой при извлечении текста из PDF.

{% endnote %}

## С чем использовать

[Отчёты на Typst](https://kirill555dg.github.io/typst-gost-7-32/) и [научные слайды Touying](https://kirill555dg.github.io/typst-defense-slides/) содержат контрольные PDF и примеры исходников. [Правила приёмки](review.md) объясняют, как проверять изменения отдельно от обновления эталона.

[Как проверить обратную сборку](roundtrip.md) через LibreOffice с нулевым порогом и отдельной проверкой размера бумаги.
