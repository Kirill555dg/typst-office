// The editor determines the page breaks. A group can never be split in half.
#set document(title: "Проверка продолжений")
#set page(paper: "a4", margin: (left: 30mm, right: 15mm, y: 20mm))
#set text(lang: "ru", size: 14pt, font: "Libertinus Serif")
#show figure.where(kind: table): set block(breakable: true)
#show figure.where(kind: table): set figure.caption(position: top, separator: [ — ])

= Журнал измерений

В таблице~#ref(<pairs>, supplement: none) для каждой серии приведены два измерения.

#figure(
  table(
    columns: (1fr, 2fr, 1fr),
    table.header([Серия], [Измерение], [Время, мс]),
    ..range(1, 25).map(i => (
      table.cell(rowspan: 2)[#i], [Первое], [#(2 * i)],
      [Второе], [#(2 * i + 1)],
    )).flatten(),
  ),
  caption: [Время выполнения запросов],
) <pairs>

Во всех сериях второе измерение на одну миллисекунду больше первого.
