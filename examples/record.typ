#set document(title: "Проверка измерений", author: "Автор примера",
  description: "Результаты серии", keywords: ("контроль", "запросы"))
// Небольшой пример преобразования. Для отчёта используйте применимый профиль.
#set page(paper: "a4", margin: (left: 30mm, right: 15mm, top: 20mm, bottom: 20mm),
  numbering: "1", number-align: center + bottom)
#set text(lang: "ru", font: "Libertinus Serif", size: 14pt)
#set par(justify: true, first-line-indent: (amount: 12.5mm, all: true))
#set heading(numbering: "1.1")
#show heading: set text(size: 14pt)
= Проверка измерений
== Первичные данные
В серии из двадцати запросов успешны восемнадцать.
Результаты представлены в таблице~#ref(<totals>, supplement: none).

#show figure.where(kind: table): set figure.caption(position: top, separator: [ — ])
#figure(
  table(
    columns: 2,
    table.header([Событие], [Количество]),
    [Успех], [18],
    [Ошибка], [2],
  ),
  caption: [Результаты серии],
) <totals>

== Расчёт
Долю успешных запросов определим по формуле~(#ref(<ratio>, supplement: none)).

#set math.equation(numbering: "(1)")
$ p = 18/20 = 0.9 $ <ratio>

Подробнее о ссылках можно прочитать в #link("https://typst.app/docs/")[документации Typst].
